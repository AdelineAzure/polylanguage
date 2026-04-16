import {
  ChangeEvent,
  MouseEvent,
  startTransition,
  SyntheticEvent,
  useDeferredValue,
  useEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import type { ReactNode } from 'react';
import {
  requestAiAlternatives,
  requestAiChat,
  requestAiConnectionTest,
  requestAiTranslation,
} from './lib/ai';
import {
  exportGlossaryWorkbook,
  importGlossaryWorkbook,
} from './lib/excel';
import {
  clearWorkspaceHandle,
  deleteFileAtPath,
  ensureWorkspaceFolders,
  ensureLocaleFolder,
  fileExists,
  listJsonFilesAtPath,
  listLocaleFolders,
  listLocaleJsonFiles,
  listWorkspaceFiles,
  loadWorkspaceHandle,
  queryWorkspacePermission,
  readJsonFile,
  saveWorkspaceHandle,
  writeJsonFile,
  writeWorkspaceBundle,
} from './lib/fs';
import {
  getLanguageLabel,
  mergeLanguageOptions,
  mergeDefaultTerms,
  normalizeSupportedLocale,
  resolveTermTarget,
  SUPPORTED_LANGUAGES,
} from './lib/glossary';
import { flattenJson, JsonValue, unflattenJson } from './lib/json';
import { createPromptFromRow, recommendTerms } from './lib/terms';
import {
  AiChatHistoryDetail,
  AiAccount,
  HistoryItem,
  LanguageOption,
  PersistedWorkspaceBundle,
  PromptDraft,
  TermMatch,
  TermItem,
  TranslationStatus,
  TranslationRow,
  WorkspaceFile,
  WorkspaceState,
} from './types';

type AppPage =
  | 'documentTranslation'
  | 'singleTranslation'
  | 'glossary'
  | 'historyGlossary'
  | 'search'
  | 'help'
  | 'settings';
type ChatMessage = {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  createdAt: string;
};

type SearchMode = 'all' | 'string' | 'term' | 'file';
type SearchStatusFilter = 'all' | 'empty' | 'normal' | 'pending' | 'confirmed';
type TranslationFilter = 'all' | 'empty' | 'normal' | 'pending' | 'confirmed';
type TranslationSort =
  | 'import-asc'
  | 'import-desc'
  | 'alpha'
  | 'unconfirmed-first'
  | 'untranslated-first';

type FileTreeNode = {
  id: string;
  name: string;
  path: string;
  kind: 'folder' | 'file';
  rowsCount: number;
  children: FileTreeNode[];
};

type GlobalSearchResult = {
  id: string;
  type: 'file' | 'entry' | 'term';
  filePath: string;
  rowId?: string;
  termId?: string;
  title: string;
  subtitle: string;
  score: number;
  status?: TranslationStatus;
};

type BatchSuggestion = {
  rowId: string;
  key: string;
  filePath: string;
  translation: string;
};

type UndoSnapshot = {
  rowId: string;
  previousSource: string;
  previousTarget: string;
  previousStatus: TranslationStatus;
};

type UploadKind = 'file' | 'folder';

type UploadDraftItem = {
  id: string;
  file: File & { webkitRelativePath?: string };
  relativePath: string;
};

type UploadConflictItem = {
  id: string;
  originalPath: string;
  action: 'overwrite' | 'coexist';
  nextPath: string;
};

type PendingFileMapping = {
  targetLocale: string;
  targetPath: string;
  selectedSourcePath: string;
  sourceOptions: string[];
};

type AiConnectionCheck = {
  status: 'idle' | 'testing' | 'success' | 'error';
  message: string;
};

type SingleImportModalState = {
  rowId: string;
  targetFilePath: string;
  conflict: boolean;
};

type AiProviderId = 'openai' | 'deerapi';
type AiSuggestionState = {
  alternatives: string[];
  notes: string;
};

type LocaleProgressSnapshot = {
  localeCode: string;
  translationMetrics: ProgressMetrics;
  glossaryMetrics: ProgressMetrics;
  hasTranslationFolder: boolean;
  isSource: boolean;
  isTarget: boolean;
};

type ProgressMetrics = {
  normal: number;
  confirmed: number;
  pending: number;
  empty: number;
  total: number;
};

type WorkspaceTreeNode = {
  id: string;
  name: string;
  path: string;
  kind: 'folder' | 'file';
  size?: number;
  updatedAt?: string;
  children: WorkspaceTreeNode[];
};

type WorkspaceTreeGroup = {
  id: string;
  label: string;
  localeCode?: string;
  nodes: WorkspaceTreeNode[];
};

type LocaleDocument = {
  filePath: string;
  flat: Record<string, string>;
};

type PromptSlotId =
  | 'source_text'
  | 'keep_words'
  | 'matched_terms'
  | 'target_language'
  | 'confirmed_history';

type PromptPreset = {
  id: string;
  title: string;
  prompt: string;
  builtIn?: boolean;
};

type SharedPromptConfig = {
  translationPrompt: string;
  chatBasePrompt: string;
  chatPresets: PromptPreset[];
};

type PromptEditorTarget =
  | {
      type: 'translation';
    }
  | {
      type: 'chat-base';
    }
  | {
      type: 'preset';
      presetId: string;
    };

type PromptEditorModalState = {
  target: PromptEditorTarget;
  heading: string;
  description: string;
  titleValue: string;
  promptValue: string;
  allowCustomTitle: boolean;
};

type PromptSlotDefinition = {
  id: PromptSlotId;
  token: string;
  label: string;
  accentClass: string;
  description: string;
};

const AI_PROVIDERS: Array<{
  id: AiProviderId;
  label: string;
  defaultBaseUrl: string;
  requestMethod: string;
  docUrl: string;
  nativeEndpoint?: string;
  defaultModel: string;
}> = [
  {
    id: 'openai',
    label: 'OpenAI',
    defaultBaseUrl: 'https://api.openai.com/v1/chat/completions',
    requestMethod: 'OpenAI Chat Completions',
    docUrl: 'https://platform.openai.com/docs/api-reference/chat/create',
    defaultModel: 'gpt-5.4',
  },
  {
    id: 'deerapi',
    label: 'DeerAPI / Gemini',
    defaultBaseUrl: 'https://api.deerapi.com/v1/chat/completions',
    requestMethod: 'OpenAI 兼容 Chat',
    docUrl: 'https://apidoc.deerapi.com/gemini-%E6%96%87%E6%9C%AC%E5%AF%B9%E8%AF%9D-354134698e0',
    nativeEndpoint: 'https://api.deerapi.com/v1beta/models/{model}:{function}',
    defaultModel: 'gemini-3.1-flash-lite',
  },
];

const SETTINGS_MAIN_SECTION_IDS = [
  'settings-ai-interface',
  'settings-ai-prompt',
  'settings-folder',
  'settings-language',
] as const;

const MODEL_OPTIONS: Array<{
  value: string;
  providerId: AiProviderId;
}> = [
  { value: 'gpt-5.4', providerId: 'openai' },
  { value: 'gpt-5.3', providerId: 'openai' },
  { value: 'gemini-3.1-flash-lite', providerId: 'deerapi' },
  { value: 'gemini-3.1-pro-preview', providerId: 'deerapi' },
];

const DEFAULT_SYSTEM_PROMPT =
  'You are a senior localization specialist. Translate carefully, keep terminology consistent, and only return JSON with keys translation, notes, and usedTerms.';
const DEFAULT_CHAT_PROMPT =
  'You are a localization collaborator. Explain terminology choices, translation risks, and style suggestions clearly.';
const DEFAULT_CHAT_SHORTER_PROMPT =
  'Prefer concise advice and, when useful, propose shorter wording.';
const DEFAULT_CHAT_OFFICIAL_PROMPT =
  'Prefer a more official and polished tone in your analysis and suggested wording.';
const DEFAULT_CHAT_FRIENDLY_PROMPT =
  'Prefer a warmer, more approachable tone in your analysis and suggested wording.';
const DEFAULT_CHAT_BALANCED_PROMPT =
  'Keep the advice balanced, practical, and consistent with the existing product voice.';

const PROMPT_CONFIG_FILE_PATH = ['.poly-language', 'prompts.json'] as const;

const PROMPT_SLOT_DEFINITIONS: PromptSlotDefinition[] = [
  {
    id: 'source_text',
    token: '{{SOURCE_TEXT}}',
    label: '原文',
    accentClass: 'slot-violet',
    description: '当前要翻译的原文内容。',
  },
  {
    id: 'keep_words',
    token: '{{KEEP_WORDS}}',
    label: '保留词',
    accentClass: 'slot-amber',
    description: '占位符、品牌名、公司名等建议保留不翻译的内容。',
  },
  {
    id: 'matched_terms',
    token: '{{MATCHED_TERMS}}',
    label: '术语',
    accentClass: 'slot-blue',
    description: '当前检索到的推荐术语内容。',
  },
  {
    id: 'target_language',
    token: '{{TARGET_LANGUAGE}}',
    label: '语言',
    accentClass: 'slot-green',
    description: '当前翻译目标语言。',
  },
  {
    id: 'confirmed_history',
    token: '{{CONFIRMED_HISTORY}}',
    label: '历史',
    accentClass: 'slot-rose',
    description: '当前条目或已选条目中，最近已确定的历史记录。',
  },
];

const DEFAULT_PROMPT_PRESETS: PromptPreset[] = [
  {
    id: 'default',
    title: '默认',
    prompt: DEFAULT_CHAT_BALANCED_PROMPT,
    builtIn: true,
  },
  {
    id: 'shorter',
    title: '更短',
    prompt: DEFAULT_CHAT_SHORTER_PROMPT,
    builtIn: true,
  },
  {
    id: 'official',
    title: '更官方',
    prompt: DEFAULT_CHAT_OFFICIAL_PROMPT,
    builtIn: true,
  },
  {
    id: 'friendly',
    title: '更亲切',
    prompt: DEFAULT_CHAT_FRIENDLY_PROMPT,
    builtIn: true,
  },
];

const DEFAULT_SHARED_PROMPT_CONFIG: SharedPromptConfig = {
  translationPrompt: [
    DEFAULT_SYSTEM_PROMPT,
    'Source text:',
    '{{SOURCE_TEXT}}',
    'Target language:',
    '{{TARGET_LANGUAGE}}',
    'Keep these placeholders / brand words unchanged if they appear:',
    '{{KEEP_WORDS}}',
    'Relevant glossary terms:',
    '{{MATCHED_TERMS}}',
  ].join('\n\n'),
  chatBasePrompt: [
    DEFAULT_CHAT_PROMPT,
    'Selected source text:',
    '{{SOURCE_TEXT}}',
    'Target language:',
    '{{TARGET_LANGUAGE}}',
    'Keep words or placeholders unchanged when appropriate:',
    '{{KEEP_WORDS}}',
    'Relevant glossary terms:',
    '{{MATCHED_TERMS}}',
    'Confirmed history references:',
    '{{CONFIRMED_HISTORY}}',
  ].join('\n\n'),
  chatPresets: DEFAULT_PROMPT_PRESETS,
};

function getProviderConfig(providerId: AiProviderId) {
  return AI_PROVIDERS.find((provider) => provider.id === providerId) || AI_PROVIDERS[0];
}

function getModelConfig(model: string) {
  return MODEL_OPTIONS.find((option) => option.value === model) || MODEL_OPTIONS[0];
}

function createDefaultAccount(providerId: AiProviderId): AiAccount {
  const provider = getProviderConfig(providerId);
  return {
    id: provider.id,
    providerId: provider.id,
    name: provider.label,
    baseUrl: provider.defaultBaseUrl,
    apiKey: '',
    model: provider.defaultModel,
    systemPrompt: DEFAULT_SYSTEM_PROMPT,
    chatDefaultPrompt: DEFAULT_CHAT_PROMPT,
    chatShorterPrompt: DEFAULT_CHAT_SHORTER_PROMPT,
    chatOfficialPrompt: DEFAULT_CHAT_OFFICIAL_PROMPT,
    chatFriendlyPrompt: DEFAULT_CHAT_FRIENDLY_PROMPT,
  };
}

const DEFAULT_ACCOUNTS: AiAccount[] = AI_PROVIDERS.map((provider) =>
  createDefaultAccount(provider.id),
);
const DEFAULT_ACCOUNT = DEFAULT_ACCOUNTS[0];

function truncatePromptTitle(value: string) {
  return Array.from(value.trim()).slice(0, 5).join('');
}

function buildLegacyPromptConfig(accounts: AiAccount[] = DEFAULT_ACCOUNTS): SharedPromptConfig {
  const primary = accounts[0] || DEFAULT_ACCOUNT;
  return {
    translationPrompt:
      primary.systemPrompt?.trim() || DEFAULT_SHARED_PROMPT_CONFIG.translationPrompt,
    chatBasePrompt:
      primary.chatDefaultPrompt?.trim() || DEFAULT_SHARED_PROMPT_CONFIG.chatBasePrompt,
    chatPresets: DEFAULT_PROMPT_PRESETS.map((preset) => ({
      ...preset,
      prompt:
        preset.id === 'shorter'
          ? primary.chatShorterPrompt?.trim() || preset.prompt
          : preset.id === 'official'
            ? primary.chatOfficialPrompt?.trim() || preset.prompt
            : preset.id === 'friendly'
              ? primary.chatFriendlyPrompt?.trim() || preset.prompt
              : preset.prompt,
    })),
  };
}

function normalizePromptPresets(
  presets: PromptPreset[] | undefined,
  legacyPresets: PromptPreset[],
) {
  const storedPresets = Array.isArray(presets) ? presets : [];
  const builtInIds = new Set(DEFAULT_PROMPT_PRESETS.map((preset) => preset.id));
  const builtInPresets = DEFAULT_PROMPT_PRESETS.map((preset) => {
    const stored = storedPresets.find((item) => item.id === preset.id);
    const legacy = legacyPresets.find((item) => item.id === preset.id);

    return {
      ...preset,
      prompt:
        stored && 'prompt' in stored
          ? stored.prompt || ''
          : legacy?.prompt || preset.prompt,
      builtIn: true,
    } satisfies PromptPreset;
  });

  const seenIds = new Set(builtInPresets.map((preset) => preset.id));
  const customPresets = storedPresets
    .filter((preset) => !builtInIds.has(preset.id))
    .map((preset) => {
      const title = truncatePromptTitle(preset.title || '');
      if (!title || seenIds.has(preset.id)) {
        return null;
      }

      seenIds.add(preset.id);
      return {
        id: preset.id || crypto.randomUUID(),
        title,
        prompt: preset.prompt || '',
      } satisfies PromptPreset;
    })
    .filter(Boolean) as PromptPreset[];

  return [...builtInPresets, ...customPresets];
}

function normalizeStoredPromptConfig(
  stored: Partial<SharedPromptConfig> | null | undefined,
  accounts: AiAccount[] = DEFAULT_ACCOUNTS,
) {
  const legacy = buildLegacyPromptConfig(accounts);
  return {
    translationPrompt:
      stored && 'translationPrompt' in stored
        ? stored.translationPrompt || ''
        : legacy.translationPrompt,
    chatBasePrompt:
      stored && 'chatBasePrompt' in stored
        ? stored.chatBasePrompt || ''
        : legacy.chatBasePrompt,
    chatPresets: normalizePromptPresets(stored?.chatPresets, legacy.chatPresets),
  } satisfies SharedPromptConfig;
}

function isConfirmedHistoryEntry(item: HistoryItem) {
  if (item.nextStatus === 'confirmed' || item.previousStatus === 'confirmed') {
    return true;
  }

  return /已确定|标记为已定|已定/.test(`${item.title} ${item.detail}`);
}

function collectProtectedTerms(rows: TranslationRow[]) {
  const values = rows.flatMap((row) => [row.source, row.target, row.key]);
  const patterns = [
    /\{\{[^{}]+\}\}/g,
    /\$\{[^{}]+\}/g,
    /\{[^{}]+\}/g,
    /%[%sdifo]/g,
    /<[^>]+>/g,
    /https?:\/\/\S+/g,
    /\b(?:[A-Z]{2,}[A-Z0-9._-]*|[A-Z][a-z]+(?:[A-Z][A-Za-z0-9]+)+|[A-Za-z]+[0-9][A-Za-z0-9._-]*)\b/g,
  ];
  const result = new Set<string>();

  values.forEach((value) => {
    patterns.forEach((pattern) => {
      const matches = value.match(pattern) || [];
      matches.forEach((match) => {
        const nextValue = match.trim();
        if (nextValue) {
          result.add(nextValue);
        }
      });
    });
  });

  return [...result].slice(0, 24);
}

function formatPromptSlotValueList(values: string[], emptyText: string) {
  if (!values.length) {
    return emptyText;
  }

  return values.map((value, index) => `${index + 1}. ${value}`).join('\n');
}

function buildPromptSlotValues(options: {
  rows: TranslationRow[];
  matchedTerms: Array<{ source: string; target: string; note?: string }>;
  historyItems: HistoryItem[];
  targetLocale: string;
  languages: LanguageOption[];
}): Record<string, string> {
  const protectedTerms = collectProtectedTerms(options.rows);
  const confirmedHistoryItems = options.historyItems
    .filter((item) => item.rowId && isConfirmedHistoryEntry(item))
    .slice(0, 8);
  const matchedTermValues = options.matchedTerms.map((term) =>
    `${term.source} => ${term.target}${term.note ? ` (${term.note})` : ''}`,
  );

  return {
    '{{SOURCE_TEXT}}': formatPromptSlotValueList(
      options.rows.map((row) => row.source.trim()).filter(Boolean),
      'No source text selected.',
    ),
    '{{KEEP_WORDS}}': formatPromptSlotValueList(
      protectedTerms,
      'No explicit placeholders or brand words detected.',
    ),
    '{{MATCHED_TERMS}}': formatPromptSlotValueList(
      matchedTermValues,
      'No matched glossary terms.',
    ),
    '{{TARGET_LANGUAGE}}': `${getLanguageLabel(options.targetLocale, options.languages)} (${options.targetLocale})`,
    '{{CONFIRMED_HISTORY}}': confirmedHistoryItems.length
      ? confirmedHistoryItems
          .map(
            (item, index) =>
              `${index + 1}. ${item.filePath || '-'} | ${item.title} | ${item.detail}`,
          )
          .join('\n')
      : 'No confirmed history records for the current selection.',
  };
}

function resolvePromptSlots(
  template: string,
  slotValues: Record<string, string>,
) {
  return Object.entries(slotValues).reduce(
    (result, [token, value]) => result.split(token).join(value),
    template,
  );
}

function getPromptPreview(value: string, max = 120) {
  const normalized = value.replace(/\s+/g, ' ').trim();
  if (!normalized) {
    return '暂无内容';
  }
  return normalized.length > max ? `${normalized.slice(0, max)}…` : normalized;
}

function renderPromptTemplatePreview(value: string) {
  if (!value) {
    return null;
  }

  const tokenMap = new Map(
    PROMPT_SLOT_DEFINITIONS.map((slot) => [slot.token, slot]),
  );
  const pattern = /(\{\{[A-Z_]+\}\})/g;
  const parts = value.split(pattern);

  return parts.map((part, index) => {
    const slot = tokenMap.get(part);
    if (!slot) {
      return <span key={`prompt-text-${index}`}>{part}</span>;
    }

    return (
      <span
        key={`prompt-slot-${slot.id}-${index}`}
        className={`prompt-inline-slot ${slot.accentClass}`}
      >
        {part}
      </span>
    );
  });
}

const DEFAULT_WORKSPACE_STATE: WorkspaceState = {
  projectName: 'poly language workspace',
  sourceLocale: 'en',
  targetLocale: 'zh',
  customLanguages: [],
  languageOrder: [],
  lastUploadLocale: 'zh',
  fileMappings: {},
  sourceFolderName: '',
  targetFolderName: '',
  rows: [],
  activeDocumentPath: null,
  selectedEntryId: null,
};

const PAGE_LABELS: Array<{ id: AppPage; label: string }> = [
  { id: 'documentTranslation', label: '文件翻译' },
  { id: 'singleTranslation', label: '字符串翻译' },
  { id: 'glossary', label: '术语库' },
  { id: 'historyGlossary', label: '其他术语库' },
  { id: 'search', label: '搜索' },
  { id: 'help', label: '帮助' },
];

const SEARCH_STATUS_OPTIONS: Array<{
  value: SearchStatusFilter;
  label: string;
}> = [
  { value: 'all', label: '全部状态' },
  { value: 'normal', label: '● 正常' },
  { value: 'pending', label: '● 待定' },
  { value: 'confirmed', label: '● 已确定' },
  { value: 'empty', label: '● 未翻译' },
];

const TRANSLATION_SORT_OPTIONS: Array<{
  value: TranslationSort;
  label: string;
}> = [
  { value: 'import-asc', label: '导入顺序 ↑' },
  { value: 'import-desc', label: '导入顺序 ↓' },
  { value: 'alpha', label: 'A → Z' },
  { value: 'unconfirmed-first', label: '未确定优先' },
  { value: 'untranslated-first', label: '未翻译优先' },
];

function isTranslationPage(page: AppPage) {
  return page === 'documentTranslation' || page === 'singleTranslation';
}

function buildCopyPath(path: string, takenPaths: Set<string>) {
  const extensionIndex = path.lastIndexOf('.');
  const base = extensionIndex > 0 ? path.slice(0, extensionIndex) : path;
  const extension = extensionIndex > 0 ? path.slice(extensionIndex) : '';
  let candidate = `${base}-副本${extension}`;
  let index = 2;

  while (takenPaths.has(candidate)) {
    candidate = `${base}-副本${index}${extension}`;
    index += 1;
  }

  return candidate;
}

function isLikelyStructuralLocaleValue(value: string) {
  const trimmed = value.trim();
  if (!trimmed) {
    return true;
  }

  if (/^(https?:\/\/|\/)/i.test(trimmed)) {
    return true;
  }

  if (
    /\.(png|jpe?g|gif|webp|svg|avif|mp4|webm|mov|mp3|wav|glb|gltf|fbx|obj|usdz|pdf)(\?|#|$)/i.test(
      trimmed,
    )
  ) {
    return true;
  }

  if (/^[a-z0-9_.-]+$/i.test(trimmed) && !/\s/.test(trimmed) && trimmed.length <= 48) {
    return true;
  }

  return false;
}

function isLikelyTranslatableLocaleValue(value: string) {
  const trimmed = value.trim();
  if (!trimmed || isLikelyStructuralLocaleValue(trimmed)) {
    return false;
  }
  return /[\p{L}]/u.test(trimmed);
}

function analyzeCopiedLocaleDocument(
  sourceFlat: Record<string, string>,
  targetFlat: Record<string, string>,
) {
  const translatableKeys = Object.keys(sourceFlat).filter((key) =>
    isLikelyTranslatableLocaleValue(String(sourceFlat[key] ?? '')),
  );

  const copiedKeys = translatableKeys.filter((key) => {
    const source = String(sourceFlat[key] ?? '').trim();
    const target = String(targetFlat[key] ?? '').trim();
    return Boolean(target) && source === target;
  });

  const copiedRate = translatableKeys.length
    ? copiedKeys.length / translatableKeys.length
    : 0;

  return {
    copiedKeys: new Set(copiedKeys),
    shouldTreatCopiedValuesAsEmpty: copiedRate >= 0.35,
  };
}

function normalizeLocaleTargetValue(
  source: string,
  target: string,
  copiedDocumentAnalysis: ReturnType<typeof analyzeCopiedLocaleDocument>,
  key: string,
) {
  if (!copiedDocumentAnalysis.shouldTreatCopiedValuesAsEmpty) {
    return target;
  }

  if (
    copiedDocumentAnalysis.copiedKeys.has(key) &&
    source.trim() &&
    target.trim() === source.trim()
  ) {
    return '';
  }

  return target;
}

function mergeLocaleRows(
  documents: Array<{
    sourceFilePath: string;
    targetFilePath: string;
    sourceFlat: Record<string, string>;
    targetFlat: Record<string, string>;
  }>,
  previousRows: TranslationRow[],
  isSourceTargetMode: boolean,
) {
  const previousMap = new Map(
    previousRows.map((row) => [createRowKey(row.filePath, row.key), row]),
  );
  const nextRows: TranslationRow[] = [];

  documents
    .sort((left, right) => left.targetFilePath.localeCompare(right.targetFilePath))
    .forEach((document) => {
      const copiedDocumentAnalysis = analyzeCopiedLocaleDocument(
        document.sourceFlat,
        document.targetFlat,
      );
      const keys = new Set([
        ...Object.keys(document.sourceFlat),
        ...Object.keys(document.targetFlat),
      ]);

      [...keys]
        .sort((left, right) => left.localeCompare(right))
        .forEach((key) => {
          const rowKey = createRowKey(document.targetFilePath, key);
          const previous = previousMap.get(rowKey);
          const source = document.sourceFlat[key] ?? previous?.source ?? '';
          const rawTarget = isSourceTargetMode
            ? source
            : document.targetFlat[key] ?? previous?.target ?? '';
          const target = isSourceTargetMode
            ? source
            : normalizeLocaleTargetValue(
                source,
                rawTarget,
                copiedDocumentAnalysis,
                key,
              );

          let status: TranslationStatus = target.trim() ? 'normal' : 'empty';
          if (!isSourceTargetMode && (previous?.status === 'pending' || previous?.status === 'confirmed')) {
            status = previous.status;
          } else if (!isSourceTargetMode && target.trim()) {
            status =
              previous?.status === 'edited' ||
              previous?.status === 'ai' ||
              previous?.status === 'imported'
                ? previous.status
                : 'imported';
          }

          nextRows.push({
            id: previous?.id || crypto.randomUUID(),
            filePath: document.targetFilePath,
            sourceFilePath: document.sourceFilePath,
            key,
            source,
            target,
            status,
            updatedAt: previous?.updatedAt || null,
          });
        });
    });

  return nextRows;
}

function PolyLanguageIcon() {
  return (
    <svg viewBox="0 0 64 64" aria-hidden="true">
      <path d="M32 10 17 20v20l15 12 15-12V20Z" />
      <path d="M32 10v42" />
      <path d="M17 20h30" />
      <path d="m17 40 15-10 15 10" />
      <path d="m17 20 15 10 15-10" />
    </svg>
  );
}

function FolderShapeIcon({ className }: { className?: string }) {
  return (
    <svg className={className} viewBox="0 0 24 24" aria-hidden="true">
      <path
        d="M3.5 7.5a2 2 0 0 1 2-2H9l1.6 1.8c.2.2.5.4.9.4h6a2 2 0 0 1 2 2v6.8a2.2 2.2 0 0 1-2.2 2.2H5.7a2.2 2.2 0 0 1-2.2-2.2Z"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M3.5 9.2h16"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
      />
    </svg>
  );
}

function FileShapeIcon({ className }: { className?: string }) {
  return (
    <svg className={className} viewBox="0 0 24 24" aria-hidden="true">
      <path
        d="M7 3.5h6.3L18 8.2v10.3a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2v-13a2 2 0 0 1 2-2Z"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M13 3.8V8h4.2"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function InfoHint({ text }: { text: string }) {
  return (
    <span className="info-hint" data-tip={text} aria-label={text} tabIndex={0}>
      ?
    </span>
  );
}

function createHistoryItem(
  type: HistoryItem['type'],
  title: string,
  detail: string,
  extra?: Partial<HistoryItem>,
): HistoryItem {
  return {
    id: crypto.randomUUID(),
    type,
    title,
    detail,
    createdAt: new Date().toISOString(),
    ...extra,
  };
}

function formatTime(value: string) {
  return new Date(value).toLocaleString();
}

function getHistoryDayKey(value: string) {
  const date = new Date(value);
  const year = String(date.getFullYear());
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function formatHistoryDayLabel(dayKey: string) {
  const todayKey = getHistoryDayKey(new Date().toISOString());
  return dayKey === todayKey ? `今天 · ${dayKey}` : dayKey;
}

function getStatusLabel(status: TranslationStatus, target = '') {
  const displayStatus = getRowDisplayStatus(status, target);
  if (displayStatus === 'pending') {
    return '待定';
  }
  if (displayStatus === 'confirmed') {
    return '已确定';
  }
  if (displayStatus === 'empty') {
    return '未翻译';
  }
  return '正常';
}

function resolveReviewStatus(
  target: string,
  nextDisplayStatus: 'normal' | 'pending' | 'confirmed',
): TranslationStatus {
  if (nextDisplayStatus === 'pending' || nextDisplayStatus === 'confirmed') {
    return nextDisplayStatus;
  }

  return target.trim() ? 'edited' : 'empty';
}

function isHistoryRevertible(item: HistoryItem) {
  return Boolean(
    item.rowId &&
      (
        item.previousSourceValue !== undefined ||
        item.previousTargetValue !== undefined ||
        item.previousStatus !== undefined
      ),
  );
}

function maskKey(value: string) {
  if (!value) {
    return '未填写';
  }
  if (value.length <= 8) {
    return '*'.repeat(value.length);
  }
  return `${value.slice(0, 4)}...${value.slice(-4)}`;
}

function normalizeStoredRow(row: Partial<TranslationRow>) {
  const nextStatus =
    row.status === 'pending' || row.status === 'confirmed'
      ? row.status
      : row.target?.trim()
        ? 'normal'
        : 'empty';

  return {
    id: row.id || crypto.randomUUID(),
    filePath: row.filePath || 'messages.json',
    sourceFilePath: row.sourceFilePath || row.filePath || 'messages.json',
    key: row.key || '',
    source: row.source || '',
    target: row.target || '',
    status: nextStatus,
    updatedAt: row.updatedAt || null,
  } as TranslationRow;
}

function normalizeStoredAccount(account: Partial<AiAccount>, index = 0): AiAccount {
  const inferredModel = account.model?.trim() || DEFAULT_ACCOUNT.model;
  const inferredProviderId =
    account.providerId === 'openai' || account.providerId === 'deerapi'
      ? account.providerId
      : getModelConfig(inferredModel).providerId;
  const provider = getProviderConfig(inferredProviderId);

  return {
    ...createDefaultAccount(inferredProviderId),
    id: account.id || provider.id || `provider-${index}`,
    providerId: inferredProviderId,
    name: account.name || provider.label,
    baseUrl: account.baseUrl?.trim() || provider.defaultBaseUrl,
    apiKey: account.apiKey || '',
    model: MODEL_OPTIONS.some((option) => option.value === inferredModel)
      ? inferredModel
      : provider.defaultModel,
    systemPrompt: account.systemPrompt || DEFAULT_SYSTEM_PROMPT,
    chatDefaultPrompt: account.chatDefaultPrompt || DEFAULT_CHAT_PROMPT,
    chatShorterPrompt: account.chatShorterPrompt || DEFAULT_CHAT_SHORTER_PROMPT,
    chatOfficialPrompt: account.chatOfficialPrompt || DEFAULT_CHAT_OFFICIAL_PROMPT,
    chatFriendlyPrompt: account.chatFriendlyPrompt || DEFAULT_CHAT_FRIENDLY_PROMPT,
  };
}

function mergeAccountsWithDefaults(items: AiAccount[]) {
  return AI_PROVIDERS.map((provider) => {
    const matched =
      items.find((account) => account.providerId === provider.id) ||
      items.find((account) => getModelConfig(account.model).providerId === provider.id) ||
      null;

    return normalizeStoredAccount(matched || { providerId: provider.id }, 0);
  });
}

function prependAiAlternative(
  current: Record<string, AiSuggestionState>,
  rowId: string,
  translation: string,
  notes: string,
) {
  const existing = current[rowId] || { alternatives: [], notes: '' };
  const nextAlternatives = [
    translation,
    ...existing.alternatives.filter((item) => item !== translation).slice(0, 3),
  ].filter(Boolean);

  return {
    ...current,
    [rowId]: {
      alternatives: nextAlternatives,
      notes: notes || existing.notes,
    },
  };
}

function normalizeStoredTerm(term: Partial<TermItem> & { target?: string }) {
  return {
    id: term.id || crypto.randomUUID(),
    source: term.source || '',
    targets:
      term.targets && Object.keys(term.targets).length > 0
        ? term.targets
        : term.target
          ? { zh: term.target }
          : {},
    note: term.note || '',
    updatedAt: term.updatedAt || new Date().toISOString(),
    usageCount: term.usageCount || 0,
  } as TermItem;
}

function normalizeRelativePath(file: File & { webkitRelativePath?: string }) {
  const relativePath = file.webkitRelativePath || file.name;
  const parts = relativePath.split('/');
  return parts.length > 1 ? parts.slice(1).join('/') : file.name;
}

function getFolderLabel(files: Array<File & { webkitRelativePath?: string }>) {
  return files[0]?.webkitRelativePath?.split('/')[0] || '';
}

function createRowKey(filePath: string, key: string) {
  return `${filePath}::${key}`;
}

function splitPath(path: string) {
  return path.split('/').filter(Boolean);
}

function getLocaleDisplayName(
  locale: string,
  languages: LanguageOption[] = SUPPORTED_LANGUAGES,
) {
  const label = getLanguageLabel(locale, languages);
  return label.replace(/\s*\([^)]*\)\s*$/, '') || locale;
}

function sortLanguageOptionsByOrder(
  languages: LanguageOption[],
  languageOrder: string[] = [],
) {
  const orderIndex = new Map(
    languageOrder.map((code, index) => [code.trim().toLowerCase(), index]),
  );
  const originalIndex = new Map(languages.map((language, index) => [language.code, index]));

  return [...languages].sort((left, right) => {
    const leftOrder = orderIndex.get(left.code);
    const rightOrder = orderIndex.get(right.code);

    if (leftOrder !== undefined || rightOrder !== undefined) {
      if (leftOrder === undefined) {
        return 1;
      }
      if (rightOrder === undefined) {
        return -1;
      }
      return leftOrder - rightOrder;
    }

    return (originalIndex.get(left.code) || 0) - (originalIndex.get(right.code) || 0);
  });
}

function getProgressPercent(filled: number, total: number) {
  if (total <= 0) {
    return 0;
  }
  return Math.max(0, Math.min(100, Math.round((filled / total) * 100)));
}

function createProgressMetrics(
  partial: Partial<ProgressMetrics> & { total?: number } = {},
): ProgressMetrics {
  const normal = partial.normal || 0;
  const confirmed = partial.confirmed || 0;
  const pending = partial.pending || 0;
  const empty = partial.empty || 0;
  const total = partial.total ?? normal + confirmed + pending + empty;
  return { normal, confirmed, pending, empty, total };
}

function buildProgressSegments(metrics: ProgressMetrics) {
  const segments: Array<{
    key: keyof Omit<ProgressMetrics, 'total'>;
    label: string;
    className: string;
    count: number;
    percent: number;
  }> = [
    {
      key: 'normal',
      label: '正常',
      className: 'yellow',
      count: metrics.normal,
      percent: getProgressPercent(metrics.normal, metrics.total),
    },
    {
      key: 'confirmed',
      label: '已确定',
      className: 'green',
      count: metrics.confirmed,
      percent: getProgressPercent(metrics.confirmed, metrics.total),
    },
    {
      key: 'pending',
      label: '未确定',
      className: 'red',
      count: metrics.pending,
      percent: getProgressPercent(metrics.pending, metrics.total),
    },
    {
      key: 'empty',
      label: '未翻译',
      className: 'blue',
      count: metrics.empty,
      percent: getProgressPercent(metrics.empty, metrics.total),
    },
  ];

  return segments.filter((segment) => segment.count > 0 || metrics.total === 0);
}

function insertWorkspaceTreeNode(
  nodes: WorkspaceTreeNode[],
  parts: string[],
  file: WorkspaceFile,
  prefix = '',
) {
  let currentNodes = nodes;
  let currentPath = prefix;

  parts.forEach((part, index) => {
    currentPath = currentPath ? `${currentPath}/${part}` : part;
    const isFile = index === parts.length - 1;
    let node = currentNodes.find(
      (item) => item.name === part && item.kind === (isFile ? 'file' : 'folder'),
    );

    if (!node) {
      node = {
        id: `${isFile ? 'file' : 'folder'}:${currentPath}`,
        name: part,
        path: currentPath,
        kind: isFile ? 'file' : 'folder',
        size: isFile ? file.size : undefined,
        updatedAt: isFile ? file.updatedAt : undefined,
        children: [],
      };
      currentNodes.push(node);
    }

    currentNodes = node.children;
  });
}

function sortWorkspaceTree(nodes: WorkspaceTreeNode[]): WorkspaceTreeNode[] {
  return [...nodes]
    .sort((left, right) => {
      if (left.kind !== right.kind) {
        return left.kind === 'folder' ? -1 : 1;
      }
      return left.name.localeCompare(right.name);
    })
    .map((node) => ({
      ...node,
      children: sortWorkspaceTree(node.children),
    }));
}

function buildWorkspaceSyncGroups(
  files: WorkspaceFile[],
  languages: LanguageOption[],
): WorkspaceTreeGroup[] {
  const groups = new Map<string, WorkspaceTreeGroup>();

  function ensureGroup(id: string, label: string, localeCode?: string) {
    if (!groups.has(id)) {
      groups.set(id, { id, label, localeCode, nodes: [] });
    }
    return groups.get(id)!;
  }

  files.forEach((file) => {
    const normalized = file.path.replace(/^\.poly-language\//, '');
    const parts = splitPath(normalized);
    if (!parts.length) {
      return;
    }

    if (parts[0] === 'locales' && parts[1]) {
      const localeCode = parts[1];
      const group = ensureGroup(
        `locale:${localeCode}`,
        getLanguageLabel(localeCode, languages),
        localeCode,
      );
      insertWorkspaceTreeNode(group.nodes, parts.slice(2), file, localeCode);
      return;
    }

    const group = ensureGroup('workspace', '工作区状态');
    insertWorkspaceTreeNode(group.nodes, parts, file);
  });

  return [...groups.values()]
    .map((group) => ({
      ...group,
      nodes: sortWorkspaceTree(group.nodes),
    }))
    .sort((left, right) => {
      if (left.id === 'workspace') {
        return -1;
      }
      if (right.id === 'workspace') {
        return 1;
      }
      return left.label.localeCompare(right.label);
    });
}

function groupRowsByDocument(rows: TranslationRow[]) {
  const grouped = new Map<string, TranslationRow[]>();

  rows.forEach((row) => {
    const current = grouped.get(row.filePath) || [];
    current.push(row);
    grouped.set(row.filePath, current);
  });

  return [...grouped.entries()]
    .map(([filePath, documentRows]) => ({
      filePath,
      rows: documentRows.sort((left, right) => left.key.localeCompare(right.key)),
    }))
    .sort((left, right) => left.filePath.localeCompare(right.filePath));
}

function groupRowsBySourceDocument(rows: TranslationRow[]) {
  const grouped = new Map<string, TranslationRow[]>();

  rows.forEach((row) => {
    const path = row.sourceFilePath || row.filePath;
    const current = grouped.get(path) || [];
    current.push(row);
    grouped.set(path, current);
  });

  return [...grouped.entries()]
    .map(([filePath, documentRows]) => ({
      filePath,
      rows: documentRows.sort((left, right) => left.key.localeCompare(right.key)),
    }))
    .sort((left, right) => left.filePath.localeCompare(right.filePath));
}

function buildDocumentJson(rows: TranslationRow[], field: 'source' | 'target') {
  return unflattenJson(
    rows.reduce<Record<string, string>>((result, row) => {
      result[row.key] = row[field];
      return result;
    }, {}),
  );
}

function buildChatContext(rows: TranslationRow[]) {
  return rows
    .map(
      (row, index) =>
        `${index + 1}. file=${row.filePath} | key=${row.key} | source=${row.source || '(empty)'} | target=${row.target || '(empty)'}`,
    )
    .join('\n');
}

function buildFileTree(
  documents: Array<{ filePath: string; rows: TranslationRow[] }>,
  locale: string,
  languages: LanguageOption[],
  rootName?: string,
): FileTreeNode[] {
  if (!documents.length) {
    return [];
  }

  const root: FileTreeNode = {
    id: `folder:locale:${locale}`,
    name: rootName || getLocaleDisplayName(locale, languages),
    path: `locale:${locale}`,
    kind: 'folder',
    rowsCount: documents.reduce((count, document) => count + document.rows.length, 0),
    children: [],
  };

  documents.forEach((document) => {
    const parts = splitPath(document.filePath);
    let current = root;

    parts.forEach((part, index) => {
      const currentPath = parts.slice(0, index + 1).join('/');
      const isFile = index === parts.length - 1;
      let nextNode = current.children.find(
        (node) => node.path === currentPath && node.kind === (isFile ? 'file' : 'folder'),
      );

      if (!nextNode) {
        nextNode = {
          id: `${isFile ? 'file' : 'folder'}:${locale}:${currentPath}`,
          name: part,
          path: isFile ? document.filePath : currentPath,
          kind: isFile ? 'file' : 'folder',
          rowsCount: isFile ? document.rows.length : 0,
          children: [],
        };
        current.children.push(nextNode);
      }

      current = nextNode;
    });
  });

  function sortNodes(nodes: FileTreeNode[]): FileTreeNode[] {
    return [...nodes]
      .sort((left, right) => {
        if (left.kind !== right.kind) {
          return left.kind === 'folder' ? -1 : 1;
        }
        return left.name.localeCompare(right.name);
      })
      .map((node) => ({
        ...node,
        children: sortNodes(node.children),
      }));
  }

  return sortNodes([root]);
}

function normalizeSearchText(value: string) {
  return value
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^\p{L}\p{N}\s._/-]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function tokenizeSearchText(value: string) {
  const normalized = normalizeSearchText(value);
  return normalized ? normalized.split(' ') : [];
}

function scoreSearchMatch(query: string, ...values: string[]) {
  const normalizedQuery = normalizeSearchText(query);
  const haystack = normalizeSearchText(values.join(' '));

  if (!normalizedQuery || !haystack) {
    return 0;
  }

  const tokens = tokenizeSearchText(query);
  if (!tokens.length) {
    return 0;
  }

  let matchedTokens = 0;
  let score = 0;

  tokens.forEach((token) => {
    if (haystack.includes(token)) {
      matchedTokens += 1;
      score += token.length * 10;
    }
  });

  if (matchedTokens === 0) {
    return 0;
  }

  if (tokens.length > 1 && matchedTokens !== tokens.length) {
    return 0;
  }

  if (haystack.includes(normalizedQuery)) {
    score += normalizedQuery.length * 24;
  }

  return score;
}

function getRowDisplayStatus(status: TranslationStatus, target: string) {
  if (status === 'pending' || status === 'confirmed') {
    return status;
  }
  return target.trim() ? 'normal' : 'empty';
}

function getSearchStatusTone(status: SearchStatusFilter) {
  switch (status) {
    case 'pending':
      return 'pending';
    case 'confirmed':
      return 'confirmed';
    case 'normal':
      return 'normal';
    case 'empty':
      return 'empty';
    default:
      return 'all';
  }
}

function sortTranslationRows(
  rows: TranslationRow[],
  allRows: TranslationRow[],
  sortMode: TranslationSort,
) {
  const orderMap = new Map(allRows.map((row, index) => [row.id, index]));
  const byImportAsc = (left: TranslationRow, right: TranslationRow) =>
    (orderMap.get(left.id) ?? 0) - (orderMap.get(right.id) ?? 0);
  const byImportDesc = (left: TranslationRow, right: TranslationRow) =>
    (orderMap.get(right.id) ?? 0) - (orderMap.get(left.id) ?? 0);

  const getPriority = (row: TranslationRow) => {
    const displayStatus = getRowDisplayStatus(row.status, row.target);
    if (sortMode === 'untranslated-first') {
      return displayStatus === 'empty' ? 0 : 1;
    }
    if (sortMode === 'unconfirmed-first') {
      return displayStatus === 'confirmed' ? 1 : 0;
    }
    return 0;
  };

  return [...rows].sort((left, right) => {
    if (sortMode === 'alpha') {
      return left.key.localeCompare(right.key) || left.source.localeCompare(right.source);
    }
    if (sortMode === 'import-desc') {
      return byImportDesc(left, right);
    }
    if (sortMode === 'untranslated-first' || sortMode === 'unconfirmed-first') {
      const priorityDiff = getPriority(left) - getPriority(right);
      if (priorityDiff !== 0) {
        return priorityDiff;
      }
    }
    return byImportAsc(left, right) || left.key.localeCompare(right.key);
  });
}

function getRowStatusMeta(status: TranslationStatus, target: string) {
  const displayStatus = getRowDisplayStatus(status, target);

  switch (displayStatus) {
    case 'empty':
      return {
        displayStatus,
        label: '未翻译',
        icon: '○',
      };
    case 'pending':
      return {
        displayStatus,
        label: '待定',
        icon: '!',
      };
    case 'confirmed':
      return {
        displayStatus,
        label: '已确定',
        icon: '✓',
      };
    default:
      return {
        displayStatus: 'normal' as const,
        label: '正常',
        icon: '✓',
      };
  }
}

function getLengthTone(source: string, target: string) {
  if (!target.trim()) {
    return 'empty';
  }

  const sourceLength = Math.max(getTextLengthUnits(source), 1);
  const targetLength = getTextLengthUnits(target);
  const ratio = Math.abs(targetLength - sourceLength) / sourceLength;

  if (ratio > 0.55) {
    return 'danger';
  }
  if (ratio > 0.25) {
    return 'warn';
  }
  return 'good';
}

function getLengthSummary(source: string, target: string) {
  return `${getTextLengthUnits(source)} / ${getTextLengthUnits(target)}`;
}

function getTextLengthUnits(text: string) {
  return new TextEncoder().encode(text).length;
}

function estimateWorkbenchTextareaRows(source: string, target: string) {
  function countVisualLines(text: string) {
    const normalized = text.trim();
    if (!normalized) {
      return 1;
    }

    return normalized.split('\n').reduce((count, segment) => {
      const segmentLength = segment.trim().length || 1;
      return count + Math.max(1, Math.ceil(segmentLength / 34));
    }, 0);
  }

  const visualLines = Math.max(countVisualLines(source), countVisualLines(target));
  return Math.max(1, Math.min(6, visualLines));
}

function scrollEntryIntoColumn(entryId: string) {
  const target = document.getElementById(`entry-${entryId}`);
  if (!target) {
    return;
  }

  const scroller = target.closest('.document-table-body, .translation-list') as HTMLElement | null;
  if (!scroller) {
    return;
  }

  const targetRect = target.getBoundingClientRect();
  const scrollerRect = scroller.getBoundingClientRect();
  const top = scroller.scrollTop + (targetRect.top - scrollerRect.top);
  const bottom = top + targetRect.height;
  const visibleTop = scroller.scrollTop;
  const visibleBottom = visibleTop + scroller.clientHeight;

  if (top < visibleTop) {
    scroller.scrollTo({
      top: Math.max(top - 12, 0),
      behavior: 'smooth',
    });
    return;
  }

  if (bottom > visibleBottom) {
    scroller.scrollTo({
      top: bottom - scroller.clientHeight + 12,
      behavior: 'smooth',
    });
  }
}

export default function App() {
  const uploadFileInputRef = useRef<HTMLInputElement | null>(null);
  const uploadFolderInputRef = useRef<HTMLInputElement | null>(null);
  const glossaryImportInputRef = useRef<HTMLInputElement | null>(null);
  const promptEditorTextareaRef = useRef<HTMLTextAreaElement | null>(null);
  const persistTimerRef = useRef<number | null>(null);
  const isHydratedRef = useRef(false);
  const targetEditStartRef = useRef<
    Record<string, { source: string; target: string; status: TranslationStatus }>
  >({});
  const promptEditorSelectionRef = useRef({ start: 0, end: 0 });
  const folderInputProps = {
    webkitdirectory: '',
    directory: '',
    multiple: true,
  } as unknown as Record<string, string | boolean>;

  const [page, setPage] = useState<AppPage>('documentTranslation');
  const [workspaceState, setWorkspaceState] =
    useState<WorkspaceState>(DEFAULT_WORKSPACE_STATE);
  const [singleRows, setSingleRows] = useState<TranslationRow[]>([]);
  const [singleActiveDocumentPath, setSingleActiveDocumentPath] = useState<string | null>(null);
  const [singleSelectedEntryId, setSingleSelectedEntryId] = useState<string | null>(null);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [terms, setTerms] = useState<TermItem[]>(mergeDefaultTerms([]));
  const [historyTerms, setHistoryTerms] = useState<TermItem[]>([]);
  const [accounts, setAccounts] = useState<AiAccount[]>(DEFAULT_ACCOUNTS);
  const [activeAccountId, setActiveAccountId] = useState<string | null>(
    DEFAULT_ACCOUNT.id,
  );
  const [workspaceHandle, setWorkspaceHandle] =
    useState<FileSystemDirectoryHandle | null>(null);
  const [workspaceStatus, setWorkspaceStatus] = useState<
    'loading' | 'ready' | 'needs-permission' | 'idle'
  >('loading');
  const [workspaceFolderName, setWorkspaceFolderName] = useState('');
  const [workspaceFiles, setWorkspaceFiles] = useState<WorkspaceFile[]>([]);
  const [workspaceLocaleCodes, setWorkspaceLocaleCodes] = useState<string[]>([]);
  const [storedLocaleTranslationProgress, setStoredLocaleTranslationProgress] =
    useState<Record<string, ProgressMetrics & { hasFolder: boolean }>>({});
  const [fileTreeSearch, setFileTreeSearch] = useState('');
  const [search, setSearch] = useState('');
  const [translationFilter, setTranslationFilter] =
    useState<TranslationFilter>('all');
  const [globalSearch, setGlobalSearch] = useState('');
  const [submittedSearch, setSubmittedSearch] = useState('');
  const [searchMode, setSearchMode] = useState<SearchMode>('all');
  const [searchStatusFilter, setSearchStatusFilter] =
    useState<SearchStatusFilter>('all');
  const [translationSort, setTranslationSort] = useState<TranslationSort>('import-asc');
  const [glossarySearch, setGlossarySearch] = useState('');
  const [selectedRowIds, setSelectedRowIds] = useState<string[]>([]);
  const [editableDocumentRowIds, setEditableDocumentRowIds] = useState<string[]>([]);
  const [createdTranslationRowIds, setCreatedTranslationRowIds] = useState<string[]>([]);
  const [promptDraft, setPromptDraft] = useState<PromptDraft | null>(null);
  const [feedback, setFeedback] = useState(
    '导入源语言和目标语言文件夹后，就可以开始按键名对照翻译。',
  );
  const [lastSavedAt, setLastSavedAt] = useState<string | null>(null);
  const [isBusy, setIsBusy] = useState(false);
  const [batchProgress, setBatchProgress] = useState('');
  const [chatInput, setChatInput] = useState('');
  const [chatMessages, setChatMessages] = useState<ChatMessage[]>([]);
  const [aiChatHistoryExpanded, setAiChatHistoryExpanded] = useState(false);
  const [selectedAiHistoryDay, setSelectedAiHistoryDay] = useState('all');
  const [promptConfig, setPromptConfig] = useState<SharedPromptConfig>(
    DEFAULT_SHARED_PROMPT_CONFIG,
  );
  const [selectedChatPromptId, setSelectedChatPromptId] = useState('default');
  const [promptEditorModal, setPromptEditorModal] = useState<PromptEditorModalState | null>(null);
  const [selectedRecommendedTermIds, setSelectedRecommendedTermIds] = useState<
    string[]
  >([]);
  const [aiSuggestionsByRow, setAiSuggestionsByRow] = useState<
    Record<string, AiSuggestionState>
  >({});
  const [batchSuggestions, setBatchSuggestions] = useState<BatchSuggestion[]>([]);
  const [glossaryVisibleLocales, setGlossaryVisibleLocales] = useState<string[]>(
    SUPPORTED_LANGUAGES.map((language) => language.code),
  );
  const [historyGlossaryVisibleLocales, setHistoryGlossaryVisibleLocales] = useState<string[]>(
    SUPPORTED_LANGUAGES.map((language) => language.code),
  );
  const [pendingGlossaryDelete, setPendingGlossaryDelete] = useState<{
    id: string;
    source: string;
  } | null>(null);
  const [isDocsPanelCollapsed, setIsDocsPanelCollapsed] = useState(false);
  const [historyExpanded, setHistoryExpanded] = useState(false);
  const [undoStack, setUndoStack] = useState<UndoSnapshot[]>([]);
  const [sourceDraft, setSourceDraft] = useState('');
  const [targetDraft, setTargetDraft] = useState('');
  const [focusedTermId, setFocusedTermId] = useState<string | null>(null);
  const [workspacePrompt, setWorkspacePrompt] = useState<{
    title: string;
    message: string;
    detail?: string;
  } | null>(null);
  const [workspacePanelOpen, setWorkspacePanelOpen] = useState(false);
  const [languageDraft, setLanguageDraft] = useState({ code: '', label: '' });
  const [expandedSettingsSectionId, setExpandedSettingsSectionId] = useState(
    'settings-ai-interface',
  );
  const [uploadModalOpen, setUploadModalOpen] = useState(false);
  const [uploadKind, setUploadKind] = useState<UploadKind>('file');
  const [uploadLocale, setUploadLocale] = useState(DEFAULT_WORKSPACE_STATE.lastUploadLocale || 'zh');
  const [uploadDrafts, setUploadDrafts] = useState<UploadDraftItem[]>([]);
  const [uploadConflicts, setUploadConflicts] = useState<UploadConflictItem[]>([]);
  const [pendingFileMappings, setPendingFileMappings] = useState<PendingFileMapping[]>([]);
  const [fileMappingModalOpen, setFileMappingModalOpen] = useState(false);
  const [pendingSourceEdit, setPendingSourceEdit] = useState<{
    rowId: string;
    previousValue: string;
    nextValue: string;
  } | null>(null);
  const [pendingHistoryRevert, setPendingHistoryRevert] = useState<HistoryItem | null>(null);
  const [pendingFolderHistoryRollback, setPendingFolderHistoryRollback] =
    useState<HistoryItem | null>(null);
  const [singleImportModal, setSingleImportModal] = useState<SingleImportModalState | null>(null);
  const [glossaryLanguageModalOpen, setGlossaryLanguageModalOpen] = useState(false);
  const [aiConnectionChecks, setAiConnectionChecks] = useState<
    Record<string, AiConnectionCheck>
  >(
    Object.fromEntries(
      AI_PROVIDERS.map((provider) => [
        provider.id,
        {
          status: 'idle',
          message: '尚未测试连接。',
        },
      ]),
    ),
  );

  const deferredSearch = useDeferredValue(search);
  const deferredSubmittedSearch = useDeferredValue(submittedSearch);
  const deferredGlossarySearch = useDeferredValue(glossarySearch);
  const directoryPickerSupported =
    typeof window !== 'undefined' && 'showDirectoryPicker' in window;

  const activeAccount =
    accounts.find((account) => account.id === activeAccountId) ?? accounts[0];
  const activeProvider = getProviderConfig(
    (activeAccount?.providerId as AiProviderId) || DEFAULT_ACCOUNT.providerId,
  );
  const availableLanguages = useMemo(
    () =>
      sortLanguageOptionsByOrder(
        mergeLanguageOptions(SUPPORTED_LANGUAGES, workspaceState.customLanguages),
        workspaceState.languageOrder || [],
      ),
    [workspaceState.customLanguages, workspaceState.languageOrder],
  );

  const workspaceTargetLocales = useMemo(() => {
    const orderedAvailableCodes = availableLanguages.map((language) => language.code);
    const orderedWorkspaceCodes = orderedAvailableCodes.filter((code) =>
      workspaceLocaleCodes.includes(code),
    );
    const extraWorkspaceCodes = workspaceLocaleCodes.filter(
      (code) => !orderedWorkspaceCodes.includes(code),
    );
    const localeCodes = workspaceLocaleCodes.length
      ? [...orderedWorkspaceCodes, ...extraWorkspaceCodes]
      : orderedAvailableCodes;
    const next = [...new Set([workspaceState.sourceLocale, ...localeCodes])];
    return next;
  }, [availableLanguages, workspaceLocaleCodes, workspaceState.sourceLocale]);

  const isOriginalTargetMode =
    workspaceState.targetLocale === workspaceState.sourceLocale;

  const uploadLocaleOptions = useMemo(
    () => {
      const orderedAvailableCodes = availableLanguages.map((language) => language.code);
      const extras = workspaceLocaleCodes.filter(
        (code) => !orderedAvailableCodes.includes(code),
      );
      return [...orderedAvailableCodes, ...extras];
    },
    [availableLanguages, workspaceLocaleCodes],
  );

  const workspaceDocuments = useMemo(
    () => groupRowsByDocument(workspaceState.rows),
    [workspaceState.rows],
  );
  const isSingleTranslationPage = page === 'singleTranslation';
  const translationRows = isSingleTranslationPage ? singleRows : workspaceState.rows;
  const translationDocuments = useMemo(
    () => groupRowsByDocument(translationRows),
    [translationRows],
  );

  const filteredDocuments = useMemo(() => {
    const query = fileTreeSearch.trim().toLowerCase();
    return translationDocuments.filter((document) =>
      query ? document.filePath.toLowerCase().includes(query) : true,
    );
  }, [fileTreeSearch, translationDocuments]);

  const fileTree = useMemo(
    () =>
      buildFileTree(
        filteredDocuments,
        isSingleTranslationPage ? 'single-translation' : workspaceState.targetLocale,
        availableLanguages,
        isSingleTranslationPage ? '字符串翻译' : undefined,
      ),
    [
      availableLanguages,
      filteredDocuments,
      isSingleTranslationPage,
      workspaceState.targetLocale,
    ],
  );

  const activeDocumentPath =
    isSingleTranslationPage
      ? singleActiveDocumentPath ?? translationDocuments[0]?.filePath ?? null
      : workspaceState.activeDocumentPath ?? translationDocuments[0]?.filePath ?? null;

  const visibleRows = useMemo(() => {
    const query = deferredSearch.trim().toLowerCase();
    const filteredRows = translationRows
      .filter((row) => row.filePath === activeDocumentPath)
      .filter((row) =>
        translationFilter === 'all'
          ? true
          : getRowDisplayStatus(row.status, row.target) === translationFilter,
      )
      .filter((row) =>
        query
          ? [row.key, row.source, row.target].some((value) =>
              value.toLowerCase().includes(query),
            )
          : true,
      );

    return sortTranslationRows(filteredRows, translationRows, translationSort);
  }, [
    activeDocumentPath,
    deferredSearch,
    translationFilter,
    translationRows,
    translationSort,
  ]);

  const selectedEntry =
    translationRows.find((row) =>
      row.id === (isSingleTranslationPage ? singleSelectedEntryId : workspaceState.selectedEntryId),
    ) ||
    visibleRows[0] ||
    null;
  const currentAiSuggestion = selectedEntry
    ? aiSuggestionsByRow[selectedEntry.id] || { alternatives: [], notes: '' }
    : { alternatives: [], notes: '' };
  const currentAiAlternatives = currentAiSuggestion.alternatives;
  const currentAiNotes = currentAiSuggestion.notes;
  const selectedEntryHistory = useMemo(() => {
    if (!selectedEntry) {
      return [];
    }

    return history.filter((item) => item.rowId === selectedEntry.id);
  }, [history, selectedEntry]);
  const aiChatHistoryItems = useMemo(
    () =>
      history.filter(
        (item): item is HistoryItem & { aiChatDetail: AiChatHistoryDetail } =>
          item.type === 'ai' && Boolean(item.aiChatDetail),
      ),
    [history],
  );
  const aiChatHistoryDayKeys = useMemo(
    () => Array.from(new Set(aiChatHistoryItems.map((item) => getHistoryDayKey(item.createdAt)))),
    [aiChatHistoryItems],
  );
  const filteredAiChatHistoryItems = useMemo(
    () =>
      selectedAiHistoryDay === 'all'
        ? aiChatHistoryItems
        : aiChatHistoryItems.filter(
            (item) => getHistoryDayKey(item.createdAt) === selectedAiHistoryDay,
          ),
    [aiChatHistoryItems, selectedAiHistoryDay],
  );
  const groupedAiChatHistoryItems = useMemo(() => {
    const grouped = new Map<string, Array<HistoryItem & { aiChatDetail: AiChatHistoryDetail }>>();

    filteredAiChatHistoryItems.forEach((item) => {
      const dayKey = getHistoryDayKey(item.createdAt);
      const current = grouped.get(dayKey) || [];
      current.push(item);
      grouped.set(dayKey, current);
    });

    return [...grouped.entries()];
  }, [filteredAiChatHistoryItems]);

  const globalSearchResults = useMemo(() => {
    const query = deferredSubmittedSearch.trim();
    if (!query) {
      return [];
    }

    const fileResults: GlobalSearchResult[] =
      searchMode === 'string' || searchMode === 'term'
        ? []
        : workspaceDocuments
            .map((document) => ({
              document,
              score: scoreSearchMatch(query, document.filePath),
            }))
            .filter((item) => item.score > 0)
            .sort((left, right) => right.score - left.score)
            .slice(0, 12)
            .map((document) => ({
              id: `file:${document.document.filePath}`,
              type: 'file',
              filePath: document.document.filePath,
              title: document.document.filePath,
              subtitle: `${document.document.rows.length} keys`,
              score: document.score,
            }));

    const entryResults: GlobalSearchResult[] =
      searchMode === 'file'
        ? []
        : workspaceState.rows
            .filter((row) =>
              searchStatusFilter === 'all'
                ? true
                : getRowDisplayStatus(row.status, row.target) === searchStatusFilter,
            )
            .map((row) => ({
              row,
              score: scoreSearchMatch(query, row.filePath, row.key, row.source, row.target),
            }))
            .filter((row) =>
              searchMode === 'term' ? false : row.score > 0,
            )
            .sort((left, right) => right.score - left.score)
            .slice(0, 28)
            .map((row) => ({
              id: `entry:${row.row.id}`,
              type: 'entry',
              filePath: row.row.filePath,
              rowId: row.row.id,
              title: row.row.source || row.row.target || row.row.key,
              subtitle: `${row.row.filePath} · ${row.row.key}`,
              score: row.score,
              status: row.row.status,
            }));

    const termResults: GlobalSearchResult[] =
      searchMode === 'file' || searchMode === 'string'
        ? []
        : terms
            .map((term) => ({
              term,
              score: scoreSearchMatch(
                query,
                term.source,
                ...availableLanguages.map((language) =>
                  resolveTermTarget(term, language.code),
                ),
              ),
            }))
            .filter((item) => item.score > 0)
            .sort((left, right) => right.score - left.score)
            .slice(0, 24)
            .map((item) => ({
              id: `term:${item.term.id}`,
              type: 'term',
              filePath: '',
              termId: item.term.id,
              title: item.term.source,
              subtitle: availableLanguages.map(
                (language) =>
                  `${language.code}: ${resolveTermTarget(item.term, language.code) || '-'}`,
              ).join(' · '),
              score: item.score,
            }));

    return [...fileResults, ...entryResults, ...termResults].sort(
      (left, right) => right.score - left.score,
    );
  }, [
    deferredSubmittedSearch,
    workspaceDocuments,
    searchMode,
    searchStatusFilter,
    terms,
    availableLanguages,
    workspaceState.rows,
  ]);

  const recommendedTerms = useMemo(
    () => recommendTerms(selectedEntry, terms, workspaceState.targetLocale, 5),
    [selectedEntry, terms, workspaceState.targetLocale],
  );

  const selectedRecommendedTerms = useMemo(
    () =>
      recommendedTerms.filter((term) =>
        selectedRecommendedTermIds.includes(term.id),
      ),
    [recommendedTerms, selectedRecommendedTermIds],
  );

  const selectedRows = useMemo(
    () => translationRows.filter((row) => selectedRowIds.includes(row.id)),
    [selectedRowIds, translationRows],
  );
  const allVisibleRowsSelected =
    visibleRows.length > 0 && visibleRows.every((row) => selectedRowIds.includes(row.id));
  const someVisibleRowsSelected =
    !allVisibleRowsSelected && visibleRows.some((row) => selectedRowIds.includes(row.id));

  const chatContextRows = useMemo(
    () => (selectedRows.length ? selectedRows : selectedEntry ? [selectedEntry] : []),
    [selectedEntry, selectedRows],
  );

  const chatMatchedTerms = useMemo(() => {
    if (selectedRecommendedTerms.length) {
      return selectedRecommendedTerms;
    }

    const matched = new Map<string, TermMatch>();
    chatContextRows.forEach((row) => {
      recommendTerms(row, terms, workspaceState.targetLocale, 4).forEach((term) => {
        if (!matched.has(term.id)) {
          matched.set(term.id, term);
        }
      });
    });

    return [...matched.values()].slice(0, 10);
  }, [
    chatContextRows,
    selectedRecommendedTerms,
    terms,
    workspaceState.targetLocale,
  ]);

  const selectedChatPrompt = useMemo(
    () =>
      promptConfig.chatPresets.find((preset) => preset.id === selectedChatPromptId) ||
      promptConfig.chatPresets[0] ||
      DEFAULT_PROMPT_PRESETS[0],
    [promptConfig.chatPresets, selectedChatPromptId],
  );

  const folderOperationHistory = useMemo(
    () => history.filter((item) => item.type === 'import' || item.type === 'export'),
    [history],
  );

  function buildTranslationPromptDraft(
    row: TranslationRow,
    matchedTerms: TermMatch[] = recommendTerms(row, terms, workspaceState.targetLocale),
  ) {
    const draft = createPromptFromRow({
      row,
      sourceLocale: workspaceState.sourceLocale,
      targetLocale: workspaceState.targetLocale,
      matchedTerms,
    });
    const relatedHistory = history.filter((item) => item.rowId === row.id);
    const slotValues = buildPromptSlotValues({
      rows: [row],
      matchedTerms,
      historyItems: relatedHistory,
      targetLocale: workspaceState.targetLocale,
      languages: availableLanguages,
    });

    return {
      ...draft,
      systemPrompt: resolvePromptSlots(promptConfig.translationPrompt, slotValues),
      slotValues,
    } satisfies PromptDraft;
  }

  const batchSuggestionMap = useMemo(
    () => new Map(batchSuggestions.map((item) => [item.rowId, item])),
    [batchSuggestions],
  );

  const filteredTerms = useMemo(() => {
    const query = deferredGlossarySearch.trim().toLowerCase();
    return terms.filter((term) =>
      [
        term.source,
        ...availableLanguages.map((language) => resolveTermTarget(term, language.code)),
      ].some((value) => value.toLowerCase().includes(query)),
    );
  }, [availableLanguages, deferredGlossarySearch, terms]);

  const stats = useMemo(() => {
    const total = workspaceState.rows.length;
    const translated = workspaceState.rows.filter((row) => row.target.trim()).length;
    const documentsCount = new Set(workspaceState.rows.map((row) => row.filePath)).size;
    return {
      documentsCount,
      total,
      translated,
      pending: total - translated,
    };
  }, [workspaceState.rows]);

  const workspaceSyncGroups = useMemo(
    () => buildWorkspaceSyncGroups(workspaceFiles, availableLanguages),
    [availableLanguages, workspaceFiles],
  );

  const glossaryProgressByLocale = useMemo(() => {
    const activeTerms = terms.filter((term) => term.source.trim());
    const glossaryTotal = activeTerms.length;

    return Object.fromEntries(
      availableLanguages.map((language) => [
        language.code,
        createProgressMetrics({
          confirmed: activeTerms.filter((term) =>
            resolveTermTarget(term, language.code).trim(),
          ).length,
          empty: activeTerms.filter(
            (term) => !resolveTermTarget(term, language.code).trim(),
          ).length,
          total: glossaryTotal,
        }),
      ]),
    ) as Record<string, ProgressMetrics>;
  }, [availableLanguages, terms]);

  const languageProgressSnapshots = useMemo(() => {
    const orderIndex = new Map(
      availableLanguages.map((language, index) => [language.code, index]),
    );

    return availableLanguages
      .map((language) => {
        const storedTranslation = storedLocaleTranslationProgress[language.code];
        const translationMetrics =
          language.code === workspaceState.targetLocale
            ? createProgressMetrics(
                workspaceState.rows.reduce(
                  (result, row) => {
                    const displayStatus = getRowDisplayStatus(row.status, row.target);
                    result[displayStatus] += 1;
                    return result;
                  },
                  createProgressMetrics(),
                ),
              )
            : language.code === workspaceState.sourceLocale
              ? createProgressMetrics({
                  confirmed: Math.max(stats.total, storedTranslation?.total || 0),
                  total: Math.max(stats.total, storedTranslation?.total || 0),
                })
              : storedTranslation || createProgressMetrics();
        const glossaryMetrics =
          glossaryProgressByLocale[language.code] || createProgressMetrics();

        return {
          localeCode: language.code,
          translationMetrics,
          glossaryMetrics,
          hasTranslationFolder:
            language.code === workspaceState.sourceLocale ||
            language.code === workspaceState.targetLocale ||
            storedTranslation?.hasFolder ||
            workspaceLocaleCodes.includes(language.code),
          isSource: language.code === workspaceState.sourceLocale,
          isTarget: language.code === workspaceState.targetLocale,
        } satisfies LocaleProgressSnapshot;
      })
      .sort(
        (left, right) =>
          (orderIndex.get(left.localeCode) || 0) - (orderIndex.get(right.localeCode) || 0),
      );
  }, [
    availableLanguages,
    glossaryProgressByLocale,
    stats.total,
    storedLocaleTranslationProgress,
    workspaceState.rows,
    workspaceLocaleCodes,
    workspaceState.sourceLocale,
    workspaceState.targetLocale,
  ]);

  useEffect(() => {
    void restoreWorkspace();
  }, []);

  useEffect(() => {
    let cancelled = false;

    async function loadStoredLocaleTranslationProgress() {
      if (!workspaceHandle || workspaceStatus !== 'ready') {
        setStoredLocaleTranslationProgress({});
        return;
      }

      const localeCodes = availableLanguages.map((language) => language.code);
      const sourceDocuments = await readLocaleDocuments(
        workspaceHandle,
        workspaceState.sourceLocale,
      );
      const sourceTotal = sourceDocuments.reduce(
        (count, document) => count + Object.keys(document.flat).length,
        0,
      );

      const snapshots = await Promise.all(
        localeCodes.map(async (localeCode) => {
          if (localeCode === workspaceState.sourceLocale) {
            return [
              localeCode,
              {
                ...createProgressMetrics({
                  confirmed: sourceTotal,
                  total: sourceTotal,
                }),
                hasFolder: true,
              },
            ] as const;
          }

          const localeDocuments = await readLocaleDocuments(workspaceHandle, localeCode);
          const localeByPath = new Map(
            localeDocuments.map((document) => [document.filePath, document.flat]),
          );
          let filled = 0;

          sourceDocuments.forEach((document) => {
            const localizedFlat = localeByPath.get(document.filePath) || {};
            const copiedDocumentAnalysis = analyzeCopiedLocaleDocument(
              document.flat,
              localizedFlat,
            );
            Object.keys(document.flat).forEach((key) => {
              const normalizedTarget = normalizeLocaleTargetValue(
                String(document.flat[key] ?? ''),
                String(localizedFlat[key] ?? ''),
                copiedDocumentAnalysis,
                key,
              );
              if (normalizedTarget.trim()) {
                filled += 1;
              }
            });
          });

          return [
            localeCode,
            {
              ...createProgressMetrics({
                normal: filled,
                empty: Math.max(sourceTotal - filled, 0),
                total: sourceTotal,
              }),
              hasFolder:
                workspaceLocaleCodes.includes(localeCode) || localeDocuments.length > 0,
            },
          ] as const;
        }),
      );

      if (!cancelled) {
        setStoredLocaleTranslationProgress(Object.fromEntries(snapshots));
      }
    }

    void loadStoredLocaleTranslationProgress();

    return () => {
      cancelled = true;
    };
  }, [
    availableLanguages,
    workspaceHandle,
    workspaceLocaleCodes,
    workspaceState.sourceLocale,
    workspaceState.targetLocale,
    workspaceStatus,
  ]);

  useEffect(() => {
    if (!selectedEntry) {
      setPromptDraft(null);
      return;
    }

    const nextDraft = buildTranslationPromptDraft(
      selectedEntry,
      selectedRecommendedTerms.length > 0 ? selectedRecommendedTerms : recommendedTerms,
    );

    setPromptDraft((current) =>
      current?.key === selectedEntry.key &&
      current.source === selectedEntry.source &&
      current.userPrompt === nextDraft.userPrompt &&
      current.systemPrompt === nextDraft.systemPrompt
        ? current
        : nextDraft,
    );
  }, [
    availableLanguages,
    history,
    promptConfig.translationPrompt,
    selectedEntry,
    recommendedTerms,
    selectedRecommendedTerms,
    workspaceState.sourceLocale,
    workspaceState.targetLocale,
  ]);

  useEffect(() => {
    if (!promptConfig.chatPresets.some((preset) => preset.id === selectedChatPromptId)) {
      setSelectedChatPromptId(promptConfig.chatPresets[0]?.id || 'default');
    }
  }, [promptConfig.chatPresets, selectedChatPromptId]);

  useEffect(() => {
    setSourceDraft(selectedEntry?.source || '');
    setTargetDraft(selectedEntry?.target || '');
  }, [selectedEntry?.id, selectedEntry?.source, selectedEntry?.target]);

  useEffect(() => {
    setSelectedRecommendedTermIds(recommendedTerms.map((term) => term.id));
  }, [recommendedTerms, selectedEntry?.id]);

  useEffect(() => {
    if (
      selectedAiHistoryDay !== 'all' &&
      !aiChatHistoryDayKeys.includes(selectedAiHistoryDay)
    ) {
      setSelectedAiHistoryDay('all');
    }
  }, [aiChatHistoryDayKeys, selectedAiHistoryDay]);

  useEffect(() => {
    const workspaceRowIds = new Set(workspaceState.rows.map((row) => row.id));
    setEditableDocumentRowIds((current) => {
      const next = current.filter((rowId) => workspaceRowIds.has(rowId));
      return next.length === current.length ? current : next;
    });
  }, [workspaceState.rows]);

  useEffect(() => {
    const allRowIds = new Set([
      ...workspaceState.rows.map((row) => row.id),
      ...singleRows.map((row) => row.id),
    ]);
    setCreatedTranslationRowIds((current) => {
      const next = current.filter((rowId) => allRowIds.has(rowId));
      return next.length === current.length ? current : next;
    });
  }, [singleRows, workspaceState.rows]);

  useEffect(() => {
    const currentSelectedEntryId = isSingleTranslationPage
      ? singleSelectedEntryId
      : workspaceState.selectedEntryId;

    if (!isTranslationPage(page) || !currentSelectedEntryId) {
      return;
    }

    const timer = window.setTimeout(() => {
      scrollEntryIntoColumn(currentSelectedEntryId);
    }, 80);

    return () => window.clearTimeout(timer);
  }, [
    activeDocumentPath,
    isSingleTranslationPage,
    page,
    singleSelectedEntryId,
    workspaceState.selectedEntryId,
  ]);

  useEffect(() => {
    const availableCodes = availableLanguages.map((language) => language.code);
    const availableCodeSet = new Set(availableCodes);
    setGlossaryVisibleLocales((current) => {
      const next = availableCodes.filter((code) => current.includes(code));
      const extraCurrent = current.filter((code) => availableCodeSet.has(code) && !next.includes(code));
      const merged = [...next, ...extraCurrent];
      return merged.length ? merged : availableCodes;
    });
  }, [availableLanguages]);

  useEffect(() => {
    if (!uploadModalOpen) {
      return;
    }
    void refreshUploadConflicts(uploadLocale, uploadDrafts);
  }, [uploadDrafts, uploadLocale, uploadModalOpen]);

  useEffect(() => {
    if (page !== 'glossary' || !focusedTermId) {
      return;
    }

    const timer = window.setTimeout(() => {
      const target = document.getElementById(`term-${focusedTermId}`);
      target?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }, 80);

    return () => window.clearTimeout(timer);
  }, [focusedTermId, page]);

  useEffect(() => {
    if (page !== 'settings' || typeof window === 'undefined') {
      return;
    }

    let frameId: number | null = null;

    const syncExpandedSettingsSection = () => {
      const viewportAnchor = 130;
      const sectionPositions = SETTINGS_MAIN_SECTION_IDS.map((sectionId) => {
        const element = document.getElementById(sectionId);
        if (!element) {
          return null;
        }
        const rect = element.getBoundingClientRect();
        return {
          sectionId,
          top: rect.top,
          distance: Math.abs(rect.top - viewportAnchor),
        };
      }).filter(
        (
          item,
        ): item is {
          sectionId: (typeof SETTINGS_MAIN_SECTION_IDS)[number];
          top: number;
          distance: number;
        } => Boolean(item),
      );

      if (!sectionPositions.length) {
        return;
      }

      const passedSections = sectionPositions.filter((item) => item.top <= viewportAnchor);
      const activeSection =
        passedSections[passedSections.length - 1] ||
        [...sectionPositions].sort((left, right) => left.distance - right.distance)[0];

      if (activeSection && activeSection.sectionId !== expandedSettingsSectionId) {
        setExpandedSettingsSectionId(activeSection.sectionId);
      }
    };

    const requestSync = () => {
      if (frameId !== null) {
        window.cancelAnimationFrame(frameId);
      }

      frameId = window.requestAnimationFrame(() => {
        syncExpandedSettingsSection();
        frameId = null;
      });
    };

    requestSync();
    window.addEventListener('scroll', requestSync, { passive: true });
    window.addEventListener('resize', requestSync);

    return () => {
      if (frameId !== null) {
        window.cancelAnimationFrame(frameId);
      }
      window.removeEventListener('scroll', requestSync);
      window.removeEventListener('resize', requestSync);
    };
  }, [expandedSettingsSectionId, page]);

  useEffect(() => {
    if (!workspaceHandle || workspaceStatus !== 'ready' || !isHydratedRef.current) {
      return;
    }

    if (persistTimerRef.current) {
      window.clearTimeout(persistTimerRef.current);
    }

    persistTimerRef.current = window.setTimeout(() => {
      void persistWorkspace('自动保存完成。');
    }, 700);

    return () => {
      if (persistTimerRef.current) {
        window.clearTimeout(persistTimerRef.current);
      }
    };
  }, [
    accounts,
    activeAccountId,
    history,
    promptConfig,
    singleRows,
    singleActiveDocumentPath,
    singleSelectedEntryId,
    terms,
    workspaceHandle,
    workspaceState,
    workspaceStatus,
  ]);

  async function restoreWorkspace() {
    try {
      const storedHandle = await loadWorkspaceHandle();
      if (!storedHandle) {
        setWorkspaceStatus('idle');
        isHydratedRef.current = true;
        return;
      }

      const permission = await queryWorkspacePermission(storedHandle);
      setWorkspaceHandle(storedHandle);
      setWorkspaceFolderName(storedHandle.name);

      if (permission !== 'granted') {
        setWorkspaceStatus('needs-permission');
        isHydratedRef.current = true;
        setFeedback('检测到上次的工作文件夹，请重新授权后继续。');
        return;
      }

      await hydrateFromFolder(storedHandle);
      setWorkspaceStatus('ready');
      setFeedback('已恢复本地工作区，可以继续翻译和管理术语。');
    } catch (error) {
      console.error(error);
      setWorkspaceStatus('idle');
      setFeedback('恢复工作文件夹失败，请重新选择。');
    } finally {
      isHydratedRef.current = true;
    }
  }

  async function hydrateFromFolder(handle: FileSystemDirectoryHandle) {
    await ensureWorkspaceFolders(handle);

    const workspace = await readJsonFile<WorkspaceState>(
      handle,
      ['.poly-language', 'state.json'],
      DEFAULT_WORKSPACE_STATE,
    );
    const storedHistory = await readJsonFile<HistoryItem[]>(
      handle,
      ['.poly-language', 'history.json'],
      [],
    );
    const storedTerms = await readJsonFile<TermItem[]>(
      handle,
      ['.poly-language', 'terms.json'],
      [],
    );
    const storedHistoryTerms = await readJsonFile<TermItem[]>(
      handle,
      ['.poly-language', 'history-terms.json'],
      [],
    );
    const storedAccounts = await readJsonFile<{
      activeAccountId: string | null;
      items: AiAccount[];
    }>(handle, ['.poly-language', 'accounts.json'], {
      activeAccountId: DEFAULT_ACCOUNT.id,
      items: DEFAULT_ACCOUNTS,
    });
    const storedPromptConfig = await readJsonFile<SharedPromptConfig | null>(
      handle,
      [...PROMPT_CONFIG_FILE_PATH],
      null,
    );
    const storedSingleRows = await readSingleTranslationDocuments(handle);

    const normalizedTerms = mergeDefaultTerms(
      storedTerms.map((term) => normalizeStoredTerm(term as TermItem & { target?: string })),
    );
    const normalizedAccounts = mergeAccountsWithDefaults(
      (storedAccounts.items.length ? storedAccounts.items : DEFAULT_ACCOUNTS).map(
        normalizeStoredAccount,
      ),
    );
    const storedActiveAccount =
      storedAccounts.items.find((account) => account.id === storedAccounts.activeAccountId) || null;
    const nextActiveProviderId =
      (storedActiveAccount?.providerId as AiProviderId | undefined) ||
      getModelConfig(storedActiveAccount?.model || DEFAULT_ACCOUNT.model).providerId;
    const nextActiveAccountId =
      normalizedAccounts.find((account) => account.providerId === nextActiveProviderId)?.id ||
      normalizedAccounts[0]?.id ||
      DEFAULT_ACCOUNT.id;
    const normalizedPromptConfig = normalizeStoredPromptConfig(
      storedPromptConfig,
      normalizedAccounts,
    );
    const localeFolders = await listLocaleFolders(handle);

    const customLanguages = mergeLanguageOptions(
      workspace.customLanguages || [],
    ).filter(
      (language) =>
        !SUPPORTED_LANGUAGES.some((item) => item.code === language.code),
    );
    const localeOptions = mergeLanguageOptions(SUPPORTED_LANGUAGES, customLanguages);
    const normalizedLanguageOrder = (workspace.languageOrder || []).filter((code, index, list) => {
      const normalizedCode = code.trim().toLowerCase();
      return (
        localeOptions.some((language) => language.code === normalizedCode) &&
        list.findIndex((item) => item.trim().toLowerCase() === normalizedCode) === index
      );
    });
    const nextSourceLocale =
      localeFolders.find((locale) => locale === (workspace.sourceLocale || '')) ||
      localeFolders.find((locale) => locale === 'en') ||
      localeFolders[0] ||
      normalizeSupportedLocale(workspace.sourceLocale || 'en', 'en', localeOptions);

    const nextTargetLocale =
      localeFolders.find((locale) => locale === (workspace.targetLocale || '')) ||
      localeFolders.find((locale) => locale !== nextSourceLocale) ||
      nextSourceLocale ||
      normalizeSupportedLocale(workspace.targetLocale || 'zh', 'zh', localeOptions);

    const sourceDocuments = await readLocaleDocuments(handle, nextSourceLocale);
    await ensureMirroredLocaleDocuments(
      handle,
      nextSourceLocale,
      localeOptions.map((language) => language.code),
      sourceDocuments,
    );
    const targetDocuments =
      nextSourceLocale === nextTargetLocale
        ? sourceDocuments
        : await readLocaleDocuments(handle, nextTargetLocale);
    const prepared = prepareMappedDocuments({
      sourceDocuments,
      targetDocuments,
      targetLocale: nextTargetLocale,
      fileMappings: workspace.fileMappings || {},
    });
    const normalizedRows = mergeLocaleRows(
      prepared.documents,
      (workspace.rows || []).map((row) => normalizeStoredRow(row)),
      nextSourceLocale === nextTargetLocale,
    );

    startTransition(() => {
      setWorkspaceState({
        ...DEFAULT_WORKSPACE_STATE,
        ...workspace,
        sourceLocale: nextSourceLocale,
        targetLocale: nextTargetLocale,
        customLanguages,
        languageOrder: normalizedLanguageOrder,
        lastUploadLocale: workspace.lastUploadLocale || nextTargetLocale,
        fileMappings: workspace.fileMappings || {},
        sourceFolderName: nextSourceLocale,
        targetFolderName: nextTargetLocale,
        rows: normalizedRows,
        activeDocumentPath:
          workspace.activeDocumentPath && normalizedRows.some((row) => row.filePath === workspace.activeDocumentPath)
            ? workspace.activeDocumentPath
            : normalizedRows[0]?.filePath || null,
        selectedEntryId:
          workspace.selectedEntryId && normalizedRows.some((row) => row.id === workspace.selectedEntryId)
            ? workspace.selectedEntryId
            : normalizedRows[0]?.id || null,
      });
      setHistory(storedHistory);
      setTerms(normalizedTerms);
      setHistoryTerms(
        storedHistoryTerms.map((term) => normalizeStoredTerm(term as TermItem & { target?: string })),
      );
      setAccounts(normalizedAccounts);
      setPromptConfig(normalizedPromptConfig);
      setSingleRows(storedSingleRows);
      setSingleActiveDocumentPath(storedSingleRows[0]?.filePath || null);
      setSingleSelectedEntryId(storedSingleRows[0]?.id || null);
      setActiveAccountId(nextActiveAccountId);
    });

    setPendingFileMappings(prepared.pendingMappings);
    setFileMappingModalOpen(prepared.pendingMappings.length > 0);

    await refreshWorkspaceFileList(handle);
  }

  async function persistWorkspace(message?: string) {
    if (!workspaceHandle) {
      return;
    }

    const bundle: PersistedWorkspaceBundle = {
      workspaceState,
      history,
      terms,
      accounts,
      activeAccountId,
    };

    await writeWorkspaceBundle(workspaceHandle, bundle);
    await writeJsonFile(workspaceHandle, [...PROMPT_CONFIG_FILE_PATH], promptConfig);
    await writeJsonFile(workspaceHandle, ['.poly-language', 'history-terms.json'], historyTerms);
    await persistSingleTranslationRows(workspaceHandle, singleRows);

    const sourceDocumentsMap = groupRowsBySourceDocument(workspaceState.rows);
    const targetDocumentsMap = groupRowsByDocument(workspaceState.rows);
    await Promise.all(
      [
        ...sourceDocumentsMap.map((document) =>
          writeJsonFile(
            workspaceHandle,
            [
              '.poly-language',
              'locales',
              workspaceState.sourceLocale,
              ...splitPath(document.filePath),
            ],
            buildDocumentJson(document.rows, 'source'),
          ),
        ),
        ...(workspaceState.targetLocale === workspaceState.sourceLocale
          ? []
          : targetDocumentsMap.map((document) =>
              writeJsonFile(
                workspaceHandle,
                [
                  '.poly-language',
                  'locales',
                  workspaceState.targetLocale,
                  ...splitPath(document.filePath),
                ],
                buildDocumentJson(document.rows, 'target'),
              ),
            )),
      ],
    );

    await ensureMirroredLocaleDocuments(
      workspaceHandle,
      workspaceState.sourceLocale,
      availableLanguages.map((language) => language.code),
      sourceDocumentsMap.map((document) => ({
        filePath: document.filePath,
        flat: document.rows.reduce<Record<string, string>>((result, row) => {
          result[row.key] = row.source;
          return result;
        }, {}),
      })),
    );

    await refreshWorkspaceFileList(workspaceHandle);
    setLastSavedAt(new Date().toISOString());
    if (message) {
      setFeedback(message);
    }
  }

  async function refreshWorkspaceFileList(
    handle: FileSystemDirectoryHandle | null = workspaceHandle,
  ) {
    if (!handle) {
      setWorkspaceFiles([]);
      setWorkspaceLocaleCodes([]);
      return;
    }
    const [files, localeCodes] = await Promise.all([
      listWorkspaceFiles(handle),
      listLocaleFolders(handle),
    ]);
    setWorkspaceFiles(files);
    setWorkspaceLocaleCodes(localeCodes);
  }

  async function readSingleTranslationDocuments(
    handle: FileSystemDirectoryHandle,
  ) {
    const files = await listJsonFilesAtPath(handle, ['.poly-language', 'single-translation']);
    const rows: TranslationRow[] = [];

    for (const entry of files) {
      const text = await entry.file.text();
      const parsed = JSON.parse(text || '[]') as Partial<TranslationRow>[];

      parsed.forEach((item) => {
        rows.push({
          ...normalizeStoredRow(item),
          filePath: entry.path,
          sourceFilePath: entry.path,
        });
      });
    }

    return rows.sort((left, right) => left.filePath.localeCompare(right.filePath));
  }

  async function persistSingleTranslationRows(
    handle: FileSystemDirectoryHandle,
    rows: TranslationRow[],
  ) {
    const groupedRows = groupRowsByDocument(rows);
    await Promise.all(
      groupedRows.map((document) =>
        writeJsonFile(
          handle,
          ['.poly-language', 'single-translation', ...splitPath(document.filePath)],
          document.rows.map((row) => ({
            id: row.id,
            key: row.key,
            source: row.source,
            target: row.target,
            status: row.status,
            updatedAt: row.updatedAt,
          })),
        ),
      ),
    );
  }

  async function readLocaleDocuments(
    handle: FileSystemDirectoryHandle,
    locale: string,
  ): Promise<LocaleDocument[]> {
    const files = await listLocaleJsonFiles(handle, locale);
    return Promise.all(
      files.map(async (entry) => {
        const text = await entry.file.text();
        const parsed = JSON.parse(text) as JsonValue;
        return {
          filePath: entry.path,
          flat: flattenJson(parsed),
        };
      }),
    );
  }

async function ensureTargetLocaleDocuments(
  handle: FileSystemDirectoryHandle,
  targetLocale: string,
  sourceDocuments: LocaleDocument[],
  targetDocuments: LocaleDocument[],
) {
  const targetPaths = new Set(targetDocuments.map((document) => document.filePath));
  const createdDocuments: LocaleDocument[] = [];

    for (const sourceDocument of sourceDocuments) {
      if (targetPaths.has(sourceDocument.filePath)) {
        continue;
      }

      const emptyFlat = Object.fromEntries(
        Object.keys(sourceDocument.flat).map((key) => [key, '']),
      );
      await writeJsonFile(
        handle,
        ['.poly-language', 'locales', targetLocale, ...splitPath(sourceDocument.filePath)],
        unflattenJson(emptyFlat),
      );
      createdDocuments.push({
        filePath: sourceDocument.filePath,
        flat: emptyFlat,
      });
    }

  return [...targetDocuments, ...createdDocuments];
}

async function ensureMirroredLocaleDocuments(
  handle: FileSystemDirectoryHandle,
  sourceLocale: string,
  localeCodes: string[],
  sourceDocuments: LocaleDocument[],
) {
  const targetLocales = [...new Set(localeCodes)]
    .map((locale) => locale.trim())
    .filter((locale) => locale && locale !== sourceLocale);

  await ensureLocaleFolder(handle, sourceLocale);

  await Promise.all(
    targetLocales.map(async (localeCode) => {
      await ensureLocaleFolder(handle, localeCode);
      const localeDocuments = await readLocaleDocuments(handle, localeCode);
      await ensureTargetLocaleDocuments(
        handle,
        localeCode,
        sourceDocuments,
        localeDocuments,
      );
    }),
  );
}

  function prepareMappedDocuments(options: {
    sourceDocuments: Array<{ filePath: string; flat: Record<string, string> }>;
    targetDocuments: Array<{ filePath: string; flat: Record<string, string> }>;
    targetLocale: string;
    fileMappings: Record<string, string>;
  }) {
    const { sourceDocuments, targetDocuments, targetLocale, fileMappings } = options;
    const sourceByPath = new Map(
      sourceDocuments.map((document) => [document.filePath, document.flat]),
    );
    const targetByPath = new Map(
      targetDocuments.map((document) => [document.filePath, document.flat]),
    );
    const documents: Array<{
      sourceFilePath: string;
      targetFilePath: string;
      sourceFlat: Record<string, string>;
      targetFlat: Record<string, string>;
    }> = [];
    const pendingMappings: PendingFileMapping[] = [];

    sourceDocuments.forEach((document) => {
      documents.push({
        sourceFilePath: document.filePath,
        targetFilePath: document.filePath,
        sourceFlat: document.flat,
        targetFlat: targetByPath.get(document.filePath) || {},
      });
    });

    targetDocuments.forEach((document) => {
      if (sourceByPath.has(document.filePath)) {
        return;
      }

      const mappingKey = `${targetLocale}:${document.filePath}`;
      const sourceFilePath = fileMappings[mappingKey];

      if (sourceFilePath && sourceByPath.has(sourceFilePath)) {
        documents.push({
          sourceFilePath,
          targetFilePath: document.filePath,
          sourceFlat: sourceByPath.get(sourceFilePath) || {},
          targetFlat: document.flat,
        });
        return;
      }

      pendingMappings.push({
        targetLocale,
        targetPath: document.filePath,
        selectedSourcePath: sourceDocuments[0]?.filePath || '',
        sourceOptions: sourceDocuments.map((item) => item.filePath),
      });
    });

    return { documents, pendingMappings };
  }

  async function syncRowsFromLocaleFolders(
    handle: FileSystemDirectoryHandle,
    sourceLocale: string,
    targetLocale: string,
    fileMappingsOverride?: Record<string, string>,
  ) {
    const sourceDocuments = await readLocaleDocuments(handle, sourceLocale);
    await ensureMirroredLocaleDocuments(
      handle,
      sourceLocale,
      availableLanguages.map((language) => language.code),
      sourceDocuments,
    );
    const isSourceTargetMode = sourceLocale === targetLocale;
    const targetDocuments = isSourceTargetMode
      ? sourceDocuments
      : await readLocaleDocuments(handle, targetLocale);
    const prepared = prepareMappedDocuments({
      sourceDocuments,
      targetDocuments,
      targetLocale,
      fileMappings: fileMappingsOverride || workspaceState.fileMappings || {},
    });
    const nextRows = mergeLocaleRows(
      prepared.documents,
      workspaceState.rows,
      isSourceTargetMode,
    );

    startTransition(() => {
      setWorkspaceState((current) => {
        const activeDocumentPath =
          current.activeDocumentPath &&
          nextRows.some((row) => row.filePath === current.activeDocumentPath)
            ? current.activeDocumentPath
            : nextRows[0]?.filePath || null;
        const selectedEntryId =
          current.selectedEntryId &&
          nextRows.some((row) => row.id === current.selectedEntryId)
            ? current.selectedEntryId
            : nextRows.find((row) => row.filePath === activeDocumentPath)?.id ||
              nextRows[0]?.id ||
              null;

        return {
          ...current,
          sourceLocale,
          targetLocale,
          lastUploadLocale: current.lastUploadLocale || targetLocale,
          sourceFolderName: sourceLocale,
          targetFolderName: targetLocale,
          rows: nextRows,
          activeDocumentPath,
          selectedEntryId,
        };
      });
    });

    setPendingFileMappings(prepared.pendingMappings);
    setFileMappingModalOpen(prepared.pendingMappings.length > 0);
    await refreshWorkspaceFileList(handle);
  }

  function pushHistory(item: HistoryItem) {
    setHistory((current) => [item, ...current]);
  }

  function saveConfirmedRowsToHistoryGlossary(rows: TranslationRow[]) {
    if (!rows.length) {
      return;
    }

    const now = new Date().toISOString();
    const sourceLocale = workspaceState.sourceLocale;
    const targetLocale = workspaceState.targetLocale;

    setHistoryTerms((current) => {
      const nextTerms = [...current];
      const indexBySource = new Map<string, number>();

      nextTerms.forEach((term, index) => {
        const key = term.source.trim().toLowerCase();
        if (key) {
          indexBySource.set(key, index);
        }
      });

      rows.forEach((row) => {
        const sourceText = row.source.trim();
        const targetText = row.target.trim();
        if (!sourceText || !targetText) {
          return;
        }

        const sourceKey = sourceText.toLowerCase();
        const existingIndex = indexBySource.get(sourceKey);
        const nextTargets: Record<string, string> = {
          [sourceLocale]: sourceText,
          ...(targetLocale !== sourceLocale ? { [targetLocale]: targetText } : {}),
        };

        if (existingIndex === undefined) {
          nextTerms.unshift({
            id: crypto.randomUUID(),
            source: sourceText,
            targets: nextTargets,
            note: '已确认历史记录',
            updatedAt: now,
            usageCount: 1,
          });
          indexBySource.set(sourceKey, 0);
          return;
        }

        const existing = nextTerms[existingIndex];
        nextTerms[existingIndex] = {
          ...existing,
          source: sourceText,
          targets: {
            ...existing.targets,
            ...nextTargets,
          },
          note: existing.note || '已确认历史记录',
          updatedAt: now,
          usageCount: existing.usageCount + 1,
        };
      });

      return nextTerms;
    });
  }

  function openWorkspacePanel(prompt?: {
    title: string;
    message: string;
    detail?: string;
  }) {
    setWorkspacePrompt(prompt || null);
    setWorkspacePanelOpen(true);
  }

  function requireWorkspace(actionLabel: string) {
    if (workspaceHandle && workspaceStatus === 'ready') {
      return true;
    }

    openWorkspacePanel({
      title: '需要先选择历史文件夹',
      message: `请先选择历史文件夹，再进行${actionLabel}。`,
      detail: '该文件夹会保存工作区状态、导出历史和本地同步文件。',
    });
    return false;
  }

  async function captureFolderOperationSnapshot(
    paths: string[],
    kind: 'import' | 'export',
    localeCode?: string,
  ) {
    if (!workspaceHandle || workspaceStatus !== 'ready') {
      return undefined;
    }

    const entries = await Promise.all(
      paths.map(async (path) => {
        const pathSegments = splitPath(path);
        const beforeExists = await fileExists(workspaceHandle, pathSegments);
        const beforeContent = beforeExists
          ? await readJsonFile<JsonValue | null>(workspaceHandle, pathSegments, null)
          : null;

        return {
          path,
          beforeExists,
          beforeContent,
        };
      }),
    );

    return {
      kind,
      localeCode,
      entries,
    };
  }

  async function rollbackFolderHistoryItem() {
    const snapshot = pendingFolderHistoryRollback?.folderSnapshot;
    if (!snapshot) {
      setPendingFolderHistoryRollback(null);
      return;
    }
    if (!requireWorkspace('回滚文件夹历史操作')) {
      return;
    }
    if (!workspaceHandle) {
      return;
    }

    try {
      for (const entry of snapshot.entries) {
        const pathSegments = splitPath(entry.path);
        if (entry.beforeExists) {
          await writeJsonFile(workspaceHandle, pathSegments, entry.beforeContent);
        } else {
          await deleteFileAtPath(workspaceHandle, pathSegments);
        }
      }

      await refreshWorkspaceFileList(workspaceHandle);
      if (
        snapshot.kind === 'import' &&
        snapshot.localeCode &&
        (
          snapshot.localeCode === workspaceState.sourceLocale ||
          snapshot.localeCode === workspaceState.targetLocale
        )
      ) {
        await syncRowsFromLocaleFolders(
          workspaceHandle,
          workspaceState.sourceLocale,
          workspaceState.targetLocale,
        );
      }

      pushHistory(
        createHistoryItem(
          'workspace',
          '回滚文件夹操作',
          `已回滚：${pendingFolderHistoryRollback?.title || '文件夹历史操作'}`,
        ),
      );
      setFeedback('已回滚该文件夹历史操作。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '回滚文件夹历史操作失败。');
    } finally {
      setPendingFolderHistoryRollback(null);
    }
  }

  async function chooseWorkspaceFolder() {
    if (!directoryPickerSupported) {
      setFeedback('当前浏览器不支持文件夹访问，请使用 Chrome 或 Edge。');
      return;
    }

    try {
      const handle = await window.showDirectoryPicker({ mode: 'readwrite' });
      await saveWorkspaceHandle(handle);
      await ensureWorkspaceFolders(handle);
      setWorkspaceHandle(handle);
      setWorkspaceFolderName(handle.name);
      await hydrateFromFolder(handle);
      setWorkspaceStatus('ready');
      setWorkspacePanelOpen(false);
      setWorkspacePrompt(null);
      pushHistory(
        createHistoryItem('workspace', '连接工作文件夹', `${handle.name} 已连接。`),
      );
      setFeedback('已读取历史文件夹内容。');
    } catch (error) {
      console.error(error);
      setFeedback('未选择工作文件夹，当前只能在页面内临时操作。');
    }
  }

  async function reconnectWorkspaceFolder() {
    if (!workspaceHandle) {
      await chooseWorkspaceFolder();
      return;
    }
    const permission = await queryWorkspacePermission(workspaceHandle, true);
    if (permission === 'granted') {
      await hydrateFromFolder(workspaceHandle);
      setWorkspaceStatus('ready');
      setWorkspacePanelOpen(false);
      setWorkspacePrompt(null);
      pushHistory(
        createHistoryItem('workspace', '重新授权工作文件夹', `${workspaceHandle.name} 已重新授权。`),
      );
      setFeedback('工作文件夹已重新授权。');
    }
  }

  async function disconnectWorkspaceFolder() {
    await clearWorkspaceHandle();
    setWorkspaceHandle(null);
    setWorkspaceStatus('idle');
    setWorkspaceFolderName('');
    setWorkspaceFiles([]);
    setWorkspacePanelOpen(false);
    setWorkspacePrompt(null);
    pushHistory(
      createHistoryItem('workspace', '断开工作文件夹', '当前工作文件夹连接已断开。'),
    );
    setFeedback('已断开工作文件夹。');
  }

  function openUploadModal(kind: UploadKind) {
    if (!requireWorkspace('上传文件')) {
      return;
    }

    setUploadKind(kind);
    setUploadLocale(workspaceState.lastUploadLocale || workspaceState.targetLocale);
    setUploadDrafts([]);
    setUploadConflicts([]);
    setUploadModalOpen(true);
  }

  async function refreshUploadConflicts(
    locale: string,
    drafts: UploadDraftItem[],
  ) {
    if (!workspaceHandle || !drafts.length) {
      setUploadConflicts([]);
      return;
    }

    const existingFiles = await listLocaleJsonFiles(workspaceHandle, locale);
    const takenPaths = new Set(existingFiles.map((item) => item.path));
    const nextConflicts: UploadConflictItem[] = [];

    drafts.forEach((draft) => {
      if (takenPaths.has(draft.relativePath)) {
        const copyPath = buildCopyPath(draft.relativePath, takenPaths);
        nextConflicts.push({
          id: draft.id,
          originalPath: draft.relativePath,
          action: 'overwrite',
          nextPath: copyPath,
        });
      } else {
        takenPaths.add(draft.relativePath);
      }
    });

    setUploadConflicts(nextConflicts);
  }

  async function collectUploadDrafts(
    files: FileList | null,
    kind: UploadKind,
  ) {
    const importedFiles = Array.from(files || []).filter((file) =>
      file.name.toLowerCase().endsWith('.json'),
    ) as Array<File & { webkitRelativePath?: string }>;

    const nextDrafts = importedFiles.map((file) => ({
      id: crypto.randomUUID(),
      file,
      relativePath: kind === 'folder' ? normalizeRelativePath(file) : file.name,
    }));

    setUploadDrafts(nextDrafts);
    await refreshUploadConflicts(uploadLocale, nextDrafts);
  }

  async function handleFolderImport(event: ChangeEvent<HTMLInputElement>) {
    await collectUploadDrafts(event.target.files, 'folder');
    event.target.value = '';
  }

  async function handleFileImport(event: ChangeEvent<HTMLInputElement>) {
    await collectUploadDrafts(event.target.files, 'file');
    event.target.value = '';
  }

  function updateUploadConflict(
    draftId: string,
    patch: Partial<Pick<UploadConflictItem, 'action' | 'nextPath'>>,
  ) {
    setUploadConflicts((current) =>
      current.map((item) =>
        item.id === draftId
          ? {
              ...item,
              ...patch,
            }
          : item,
      ),
    );
  }

  async function submitUploadDrafts() {
    if (!workspaceHandle) {
      return;
    }
    if (!uploadDrafts.length) {
      setFeedback('请先在弹窗中选择要上传的 JSON 文件或文件夹。');
      return;
    }

    const conflictMap = new Map(uploadConflicts.map((item) => [item.id, item]));
    const finalPaths = new Map<string, string>();
    const takenPaths = new Set<string>();

    for (const draft of uploadDrafts) {
      const conflict = conflictMap.get(draft.id);
      const finalPath =
        conflict?.action === 'coexist'
          ? conflict.nextPath.trim()
          : draft.relativePath;

      if (!finalPath) {
        setFeedback('存在空的文件路径，请先调整冲突处理结果。');
        return;
      }
      if (takenPaths.has(finalPath)) {
        setFeedback('上传结果中存在重复文件名，请先调整冲突处理结果。');
        return;
      }

      takenPaths.add(finalPath);
      finalPaths.set(draft.id, finalPath);
    }

    await ensureLocaleFolder(workspaceHandle, uploadLocale);
    const writtenPaths = uploadDrafts.map((draft) => {
      const finalPath = finalPaths.get(draft.id) || draft.relativePath;
      return `.poly-language/locales/${uploadLocale}/${finalPath}`;
    });
    const folderSnapshot = await captureFolderOperationSnapshot(
      writtenPaths,
      'import',
      uploadLocale,
    );

    for (const draft of uploadDrafts) {
      const text = await draft.file.text();
      const parsed = JSON.parse(text) as JsonValue;
      const finalPath = finalPaths.get(draft.id) || draft.relativePath;
      await writeJsonFile(
        workspaceHandle,
        ['.poly-language', 'locales', uploadLocale, ...splitPath(finalPath)],
        parsed,
      );
    }

    await refreshWorkspaceFileList(workspaceHandle);
    if (
      uploadLocale === workspaceState.sourceLocale ||
      uploadLocale === workspaceState.targetLocale
    ) {
      await syncRowsFromLocaleFolders(
        workspaceHandle,
        workspaceState.sourceLocale,
        workspaceState.targetLocale,
      );
    }

    setWorkspaceState((current) => ({
      ...current,
      lastUploadLocale: uploadLocale,
    }));
    pushHistory(
      createHistoryItem(
        'import',
        `上传${uploadKind === 'folder' ? '文件夹' : '文件'}`,
        `${uploadLocale} 目录已写入 ${uploadDrafts.length} 个文件。`,
        {
          folderSnapshot,
        },
      ),
    );
    setFeedback(`${uploadLocale} 语言文件夹已更新。`);
    setUploadDrafts([]);
    setUploadConflicts([]);
    setUploadModalOpen(false);
  }

  function selectDocument(filePath: string) {
    if (page === 'singleTranslation') {
      const currentRow = singleRows.find((row) => row.id === singleSelectedEntryId) || null;
      if (currentRow && currentRow.filePath !== filePath) {
        cleanupBlankCreatedRow(currentRow.id, 'single');
      }
      const firstRow = singleRows.find((row) => row.filePath === filePath) || null;
      setSingleActiveDocumentPath(filePath);
      setSingleSelectedEntryId((current) =>
        current &&
        singleRows.some((row) => row.id === current && row.filePath === filePath)
          ? current
          : firstRow?.id || null,
      );
      setSelectedRowIds([]);
      return;
    }

    const currentRow =
      workspaceState.rows.find((row) => row.id === workspaceState.selectedEntryId) || null;
    if (currentRow && currentRow.filePath !== filePath) {
      cleanupBlankCreatedRow(currentRow.id, 'document');
    }
    const firstRow = workspaceState.rows.find((row) => row.filePath === filePath) || null;
    setWorkspaceState((current) => ({
      ...current,
      activeDocumentPath: filePath,
      selectedEntryId:
        current.selectedEntryId &&
        current.rows.some((row) => row.id === current.selectedEntryId && row.filePath === filePath)
          ? current.selectedEntryId
          : firstRow?.id || null,
    }));
    setSelectedRowIds([]);
  }

  function selectRow(rowId: string) {
    if (page === 'singleTranslation') {
      if (singleSelectedEntryId && singleSelectedEntryId !== rowId) {
        cleanupBlankCreatedRow(singleSelectedEntryId, 'single');
      }
      setSingleSelectedEntryId(rowId);
      return;
    }
    if (workspaceState.selectedEntryId && workspaceState.selectedEntryId !== rowId) {
      cleanupBlankCreatedRow(workspaceState.selectedEntryId, 'document');
    }
    setWorkspaceState((current) => ({ ...current, selectedEntryId: rowId }));
  }

  async function handleTargetLocaleChange(locale: string) {
    if (!workspaceHandle || workspaceStatus !== 'ready') {
      setFeedback('请先连接历史文件夹。');
      return;
    }

    await syncRowsFromLocaleFolders(
      workspaceHandle,
      workspaceState.sourceLocale,
      locale,
    );
    setFeedback(
      locale === workspaceState.sourceLocale
        ? '已切换到原文模式。'
        : `已切换到 ${locale} 语言文件夹。`,
    );
  }

  async function applyPendingFileMappings() {
    if (!workspaceHandle) {
      return;
    }

    const invalidMapping = pendingFileMappings.some(
      (item) => !item.selectedSourcePath.trim(),
    );
    if (invalidMapping) {
      setFeedback('请先为所有译文文件选择对应的英文文件。');
      return;
    }

    const nextFileMappings = {
      ...(workspaceState.fileMappings || {}),
      ...Object.fromEntries(
        pendingFileMappings.map((item) => [
          `${item.targetLocale}:${item.targetPath}`,
          item.selectedSourcePath,
        ]),
      ),
    };

    setWorkspaceState((current) => ({
      ...current,
      fileMappings: nextFileMappings,
    }));
    setFileMappingModalOpen(false);

    await syncRowsFromLocaleFolders(
      workspaceHandle,
      workspaceState.sourceLocale,
      workspaceState.targetLocale,
      nextFileMappings,
    );
  }

  function jumpToLocation(
    filePath: string,
    rowId?: string,
    nextPage: AppPage = 'documentTranslation',
  ) {
    if (page === 'singleTranslation' && singleSelectedEntryId) {
      cleanupBlankCreatedRow(singleSelectedEntryId, 'single');
    }
    if (page === 'documentTranslation' && workspaceState.selectedEntryId) {
      const currentRow =
        workspaceState.rows.find((row) => row.id === workspaceState.selectedEntryId) || null;
      if (
        currentRow &&
        (currentRow.filePath !== filePath || currentRow.id !== (rowId || currentRow.id))
      ) {
        cleanupBlankCreatedRow(workspaceState.selectedEntryId, 'document');
      }
    }
    setPage(nextPage);
    setWorkspaceState((current) => {
      const firstRow = current.rows.find((row) => row.filePath === filePath) || null;
      return {
        ...current,
        activeDocumentPath: filePath,
        selectedEntryId: rowId || firstRow?.id || null,
      };
    });
  }

  function executeGlobalSearch() {
    setSubmittedSearch(globalSearch.trim());
    setPage('search');
  }

  function openSearchResult(result: GlobalSearchResult) {
    if (result.type === 'term' && result.termId) {
      setPage('glossary');
      setFocusedTermId(result.termId);
      return;
    }

    jumpToLocation(
      result.filePath,
      result.rowId,
      'documentTranslation',
    );
  }

  function toggleRowSelection(rowId: string) {
    setSelectedRowIds((current) =>
      current.includes(rowId)
        ? current.filter((id) => id !== rowId)
        : [...current, rowId],
    );
  }

  function selectAllVisibleRows() {
    setSelectedRowIds(visibleRows.map((row) => row.id));
  }

  function clearSelectedRows() {
    setSelectedRowIds([]);
  }

  function isBlankTranslationDraft(row: TranslationRow | null) {
    return Boolean(row && !row.key.trim() && !row.source.trim() && !row.target.trim());
  }

  function cleanupBlankCreatedRow(rowId: string | null, mode: 'single' | 'document') {
    if (!rowId || !createdTranslationRowIds.includes(rowId)) {
      return;
    }

    if (mode === 'single') {
      const row = singleRows.find((item) => item.id === rowId) || null;
      if (!isBlankTranslationDraft(row)) {
        return;
      }

      setSingleRows((current) => current.filter((item) => item.id !== rowId));
      setSingleSelectedEntryId((current) => (current === rowId ? null : current));
    } else {
      const row = workspaceState.rows.find((item) => item.id === rowId) || null;
      if (!isBlankTranslationDraft(row)) {
        return;
      }

      setWorkspaceState((current) => ({
        ...current,
        rows: current.rows.filter((item) => item.id !== rowId),
        selectedEntryId: current.selectedEntryId === rowId ? null : current.selectedEntryId,
      }));
      setEditableDocumentRowIds((current) => current.filter((id) => id !== rowId));
    }

    setCreatedTranslationRowIds((current) => current.filter((id) => id !== rowId));
    setSelectedRowIds((current) => current.filter((id) => id !== rowId));
  }

  function createDocumentTranslationRow() {
    if (!activeDocumentPath) {
      setFeedback('请先选择一个文件，再新增条目。');
      return;
    }
    if (workspaceState.selectedEntryId) {
      cleanupBlankCreatedRow(workspaceState.selectedEntryId, 'document');
    }

    const row: TranslationRow = {
      id: crypto.randomUUID(),
      filePath: activeDocumentPath,
      sourceFilePath: activeDocumentPath,
      key: '',
      source: '',
      target: '',
      status: 'empty',
      updatedAt: new Date().toISOString(),
    };

    setWorkspaceState((current) => ({
      ...current,
      rows: [...current.rows, row],
      activeDocumentPath,
      selectedEntryId: row.id,
    }));
    setEditableDocumentRowIds((current) => [...current, row.id]);
    setCreatedTranslationRowIds((current) => [...current, row.id]);
    setSelectedRowIds([]);
    setSearch('');
    setTranslationFilter('all');
    pushHistory(
      createHistoryItem('edit', '新增文件翻译条目', `${activeDocumentPath} 已新增 1 条待处理内容。`, {
        rowId: row.id,
        filePath: activeDocumentPath,
      }),
    );
    setFeedback('已新增文件翻译条目。');
  }

  async function persistCurrentDocument() {
    if (!activeDocumentPath) {
      setFeedback('请先选择一个文件。');
      return;
    }
    if (!requireWorkspace('写入当前文件')) {
      return;
    }

    const documentRows = workspaceState.rows.filter(
      (row) => row.filePath === activeDocumentPath,
    );
    if (!documentRows.length) {
      setFeedback('当前文件没有可写入的内容。');
      return;
    }

    try {
      await persistWorkspace(`${activeDocumentPath} 已写入工作文件夹。`);
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '写入当前文件失败。');
    }
  }

  function beginTargetEdit(row: TranslationRow) {
    if (!targetEditStartRef.current[row.id]) {
      targetEditStartRef.current[row.id] = {
        source: row.source,
        target: row.target,
        status: row.status,
      };
    }
  }

  function commitTargetEdit(rowId: string) {
    const snapshot = targetEditStartRef.current[rowId];
    if (!snapshot) {
      return;
    }

    const currentRow = translationRows.find((row) => row.id === rowId) || null;
    delete targetEditStartRef.current[rowId];
    if (!currentRow) {
      return;
    }

    if (snapshot.target === currentRow.target && snapshot.status === currentRow.status) {
      return;
    }

    pushHistory(
      createHistoryItem(
        'edit',
        page !== 'singleTranslation' && isOriginalTargetMode
          ? '修改原文与译文'
          : '修改译文',
        `${currentRow.key}: ${snapshot.target || '空'} -> ${currentRow.target || '空'}`,
        {
          rowId: currentRow.id,
          filePath: currentRow.filePath,
          previousSourceValue:
            page !== 'singleTranslation' && isOriginalTargetMode ? snapshot.source : undefined,
          sourceValue:
            page !== 'singleTranslation' && isOriginalTargetMode
              ? currentRow.source
              : undefined,
          previousTargetValue: snapshot.target,
          targetValue: currentRow.target,
          previousStatus: snapshot.status,
          nextStatus: currentRow.status,
        },
      ),
    );
  }

  function rememberUndoSnapshot(row: TranslationRow | null) {
    if (!row) {
      return;
    }

    setUndoStack((current) => [
      {
        rowId: row.id,
        previousSource: row.source,
        previousTarget: row.target,
        previousStatus: row.status,
      },
      ...current,
    ]);
  }

  function updateRowValue(
    rowId: string,
    field: 'target' | 'source',
    value: string,
    statusOverride?: TranslationRow['status'],
  ) {
    const previousRow = translationRows.find((row) => row.id === rowId) || null;
    if (!previousRow) {
      return;
    }

    const nextStatus =
      statusOverride ||
      (field === 'target'
        ? value.trim()
          ? 'edited'
          : 'empty'
        : previousRow.status);

    const shouldMirrorSource =
      page !== 'singleTranslation' && isOriginalTargetMode && field === 'target';

    if (
      previousRow[field] === value &&
      previousRow.status === nextStatus &&
      (!shouldMirrorSource || previousRow.source === value)
    ) {
      return;
    }

    rememberUndoSnapshot(previousRow);
    const updater = (row: TranslationRow) =>
      row.id === rowId
        ? {
            ...row,
            [field]: value,
            ...(shouldMirrorSource ? { source: value } : {}),
            status: nextStatus,
            updatedAt: new Date().toISOString(),
          }
        : row;

    if (page === 'singleTranslation') {
      setSingleRows((current) => current.map(updater));
      return;
    }

    setWorkspaceState((current) => ({
      ...current,
      rows: current.rows.map(updater),
    }));
  }

  function updateRowKey(rowId: string, value: string) {
    const previousRow = translationRows.find((row) => row.id === rowId) || null;
    if (!previousRow || previousRow.key === value) {
      return;
    }

    rememberUndoSnapshot(previousRow);
    const updater = (row: TranslationRow) =>
      row.id === rowId
        ? {
            ...row,
            key: value,
            updatedAt: new Date().toISOString(),
          }
        : row;

    if (page === 'singleTranslation') {
      setSingleRows((current) => current.map(updater));
      return;
    }

    setWorkspaceState((current) => ({
      ...current,
      rows: current.rows.map(updater),
    }));
  }

  function updateRowReviewStatus(
    rowId: string,
    nextDisplayStatus: 'normal' | 'pending' | 'confirmed',
  ) {
    const previousRow = translationRows.find((row) => row.id === rowId) || null;
    if (!previousRow) {
      return;
    }

    const nextStatus = resolveReviewStatus(previousRow.target, nextDisplayStatus);

    if (previousRow.status === nextStatus) {
      return;
    }

    rememberUndoSnapshot(previousRow);
    const updater = (row: TranslationRow) =>
      row.id === rowId
        ? {
            ...row,
            status: nextStatus,
            updatedAt: new Date().toISOString(),
          }
        : row;

    if (page === 'singleTranslation') {
      setSingleRows((current) => current.map(updater));
    } else {
      setWorkspaceState((current) => ({
        ...current,
        rows: current.rows.map(updater),
      }));
    }
    if (nextDisplayStatus === 'confirmed') {
      saveConfirmedRowsToHistoryGlossary([previousRow]);
    }
    pushHistory(
      createHistoryItem(
        'edit',
        '更新条目状态',
        `${previousRow.key}: ${getStatusLabel(previousRow.status, previousRow.target)} -> ${
          nextDisplayStatus === 'normal'
            ? '正常'
            : nextDisplayStatus === 'pending'
              ? '待定'
              : '已确定'
        }`,
        {
          rowId: previousRow.id,
          filePath: previousRow.filePath,
          previousTargetValue: previousRow.target,
          targetValue: previousRow.target,
          sourceValue: previousRow.source,
          sourceLocaleCode: workspaceState.sourceLocale,
          targetLocaleCode: workspaceState.targetLocale,
          previousStatus: previousRow.status,
          nextStatus,
        },
      ),
    );
  }

  function applyReviewStatusToSelection(
    nextDisplayStatus: 'normal' | 'pending' | 'confirmed',
  ) {
    const targetRowIds = selectedRowIds.length
      ? selectedRowIds
      : selectedEntry
        ? [selectedEntry.id]
        : [];

    if (!targetRowIds.length) {
      setFeedback('请先勾选条目，或先选中当前条目。');
      return;
    }

    const targetRows = translationRows.filter((row) => targetRowIds.includes(row.id));
    if (!targetRows.length) {
      return;
    }

    setUndoStack((current) => [
      ...targetRows.map((row) => ({
        rowId: row.id,
        previousSource: row.source,
        previousTarget: row.target,
        previousStatus: row.status,
      })),
      ...current,
    ]);

    const updater = (row: TranslationRow) => {
      if (!targetRowIds.includes(row.id)) {
        return row;
      }

      const nextStatus = resolveReviewStatus(row.target, nextDisplayStatus);

      return {
        ...row,
        status: nextStatus,
        updatedAt: new Date().toISOString(),
      };
    };

    if (page === 'singleTranslation') {
      setSingleRows((current) => current.map(updater));
    } else {
      setWorkspaceState((current) => ({
        ...current,
        rows: current.rows.map(updater),
      }));
    }
    if (nextDisplayStatus === 'confirmed') {
      saveConfirmedRowsToHistoryGlossary(
        targetRows.filter((row) => row.target.trim()),
      );
    }

    targetRows.forEach((row) => {
      const nextStatus = resolveReviewStatus(row.target, nextDisplayStatus);

      pushHistory(
        createHistoryItem(
          'edit',
          '更新条目状态',
          `${row.key}: ${getStatusLabel(row.status, row.target)} -> ${getStatusLabel(
            nextStatus,
            row.target,
          )}`,
          {
            rowId: row.id,
            filePath: row.filePath,
            previousTargetValue: row.target,
            targetValue: row.target,
            sourceValue: row.source,
            sourceLocaleCode: workspaceState.sourceLocale,
            targetLocaleCode: workspaceState.targetLocale,
            previousStatus: row.status,
            nextStatus,
          },
        ),
      );
    });

    setFeedback(
      `已更新 ${targetRows.length} 条状态。`,
    );
  }

  function revertHistoryItem() {
    if (!pendingHistoryRevert?.rowId) {
      return;
    }

    const historySummary = pendingHistoryRevert.detail;
    const updater = (row: TranslationRow) =>
      row.id === pendingHistoryRevert.rowId
        ? {
            ...row,
            source:
              pendingHistoryRevert.previousSourceValue !== undefined
                ? pendingHistoryRevert.previousSourceValue
                : row.source,
            target:
              pendingHistoryRevert.previousTargetValue !== undefined
                ? pendingHistoryRevert.previousTargetValue
                : row.target,
            status:
              pendingHistoryRevert.previousStatus !== undefined
                ? pendingHistoryRevert.previousStatus
                : row.status,
            updatedAt: new Date().toISOString(),
          }
        : row;

    if (singleRows.some((row) => row.id === pendingHistoryRevert.rowId)) {
      setSingleActiveDocumentPath(pendingHistoryRevert.filePath || singleActiveDocumentPath);
      setSingleSelectedEntryId(pendingHistoryRevert.rowId || null);
      setSingleRows((current) => current.map(updater));
    } else {
      setWorkspaceState((current) => ({
        ...current,
        activeDocumentPath: pendingHistoryRevert.filePath || current.activeDocumentPath,
        selectedEntryId: pendingHistoryRevert.rowId || null,
        rows: current.rows.map(updater),
      }));
    }

    pushHistory(
      createHistoryItem(
        'edit',
        '回退历史版本',
        `已回退：${historySummary}`,
      ),
    );
    setFeedback('已回退到所选历史版本。');
    setPendingHistoryRevert(null);
  }

  function undoLastChange() {
    const snapshot = undoStack[0];
    if (!snapshot) {
      setFeedback('当前没有可撤回的操作。');
      return;
    }

    setUndoStack((current) => current.slice(1));
    const updater = (row: TranslationRow) =>
      row.id === snapshot.rowId
        ? {
            ...row,
            source: snapshot.previousSource,
            target: snapshot.previousTarget,
            status: snapshot.previousStatus,
            updatedAt: new Date().toISOString(),
          }
        : row;

    if (singleRows.some((row) => row.id === snapshot.rowId)) {
      setSingleRows((current) => current.map(updater));
    } else {
      setWorkspaceState((current) => ({
        ...current,
        rows: current.rows.map(updater),
      }));
    }
    pushHistory(createHistoryItem('edit', '撤回修改', '已撤回最近一次条目修改。'));
    setFeedback('已撤回上一次修改。');
  }

  async function testAiConnection(providerId: AiProviderId) {
    const account = accounts.find((item) => item.providerId === providerId) || null;
    if (!account) {
      setFeedback('请先填写 AI 服务配置。');
      return;
    }

    setAiConnectionChecks((current) => ({
      ...current,
      [providerId]: {
        status: 'testing',
        message: '正在测试连接...',
      },
    }));

    try {
      const result = await requestAiConnectionTest({ account });
      setAiConnectionChecks((current) => ({
        ...current,
        [providerId]: {
          status: 'success',
          message: `连接成功：${result || 'OK'}`,
        },
      }));
      setFeedback('AI 连接测试成功。');
    } catch (error) {
      const message =
        error instanceof Error
          ? error.message.trim().split('\n')[0] || '连接失败。'
          : '连接失败。';
      setAiConnectionChecks((current) => ({
        ...current,
        [providerId]: {
          status: 'error',
          message,
        },
      }));
      setFeedback(message);
    }
  }

  async function testActiveAiConnection() {
    if (!activeAccount) {
      setFeedback('请先填写 AI 服务配置。');
      return;
    }
    await testAiConnection(activeAccount.providerId as AiProviderId);
  }

  async function copyTargetText(row: TranslationRow) {
    if (!row.target.trim()) {
      setFeedback('当前条目还没有可复制的译文。');
      return;
    }

    try {
      await navigator.clipboard.writeText(row.target);
      setFeedback(`${row.key} 的译文已复制。`);
    } catch (error) {
      console.error(error);
      setFeedback('复制失败，请检查浏览器权限。');
    }
  }

  function confirmSourceDraft() {
    if (!selectedEntry || sourceDraft === selectedEntry.source) {
      return;
    }

    setPendingSourceEdit({
      rowId: selectedEntry.id,
      previousValue: selectedEntry.source,
      nextValue: sourceDraft,
    });
  }

  function applyPendingSourceEdit() {
    if (!pendingSourceEdit) {
      return;
    }

    const row = workspaceState.rows.find((item) => item.id === pendingSourceEdit.rowId) || null;
    updateRowValue(pendingSourceEdit.rowId, 'source', pendingSourceEdit.nextValue);
    pushHistory(
      createHistoryItem(
        'edit',
        '修改原文',
        `${row?.key || '当前条目'}: ${pendingSourceEdit.previousValue || '空'} -> ${
          pendingSourceEdit.nextValue || '空'
        }`,
        {
          rowId: pendingSourceEdit.rowId,
          filePath: row?.filePath,
          previousSourceValue: pendingSourceEdit.previousValue,
          sourceValue: pendingSourceEdit.nextValue,
          previousStatus: row?.status,
          nextStatus: row?.status,
        },
      ),
    );
    setFeedback('原文已更新。');
    setPendingSourceEdit(null);
  }

  function cancelPendingSourceEdit() {
    setPendingSourceEdit(null);
    setSourceDraft(selectedEntry?.source || '');
  }

  async function translateOneRow(row: TranslationRow, draft?: PromptDraft) {
    if (!activeAccount) {
      setFeedback('请先在设置中填写 AI 网站和 Key。');
      return;
    }

    const currentDraft =
      draft ??
      buildTranslationPromptDraft(
        row,
        recommendTerms(row, terms, workspaceState.targetLocale),
      );

    setIsBusy(true);
    try {
      const result = await requestAiTranslation({
        account: activeAccount,
        systemPrompt: currentDraft.systemPrompt,
        userPrompt: currentDraft.userPrompt,
      });

      rememberUndoSnapshot(row);
      const updater = (item: TranslationRow) =>
        item.id === row.id
          ? {
              ...item,
              target: result.translation,
              status: 'ai' as const,
              updatedAt: new Date().toISOString(),
            }
          : item;

      if (page === 'singleTranslation') {
        setSingleRows((current) => current.map(updater));
      } else {
        setWorkspaceState((current) => ({
          ...current,
          rows: current.rows.map(updater),
        }));
      }
      setAiSuggestionsByRow((current) => ({
        ...current,
        [row.id]: {
          alternatives: result.translation ? [result.translation] : [],
          notes: result.notes,
        },
      }));

      pushHistory(
        createHistoryItem(
          'ai',
          'AI 翻译',
          `${row.key}: ${row.target || '空'} -> ${result.translation || '空'}`,
          {
            rowId: row.id,
            filePath: row.filePath,
            previousTargetValue: row.target,
            targetValue: result.translation,
            previousStatus: row.status,
            nextStatus: 'ai',
          },
        ),
      );
      setFeedback(result.notes || `${row.key} 已完成 AI 翻译。`);
    } finally {
      setIsBusy(false);
    }
  }

  async function translateCurrentRow() {
    if (!selectedEntry) {
      setFeedback('请先选中一个条目。');
      return;
    }
    try {
      await translateOneRow(selectedEntry, promptDraft || undefined);
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : 'AI 翻译失败。');
    }
  }

  async function translateSelectedRows() {
    if (!selectedRows.length) {
      setFeedback('请先勾选要翻译的条目。');
      return;
    }

    setBatchProgress(`正在翻译 ${selectedRows.length} 个已选条目`);
    try {
      for (let index = 0; index < selectedRows.length; index += 1) {
        const row = selectedRows[index];
        setBatchProgress(`AI 翻译 ${index + 1}/${selectedRows.length}: ${row.key}`);
        await translateOneRow(row);
      }
      setFeedback('已完成所选条目的 AI 建议。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '批量翻译失败。');
    } finally {
      setBatchProgress('');
    }
  }

  async function translateVisibleRows() {
    if (!visibleRows.length) {
      setFeedback('当前文件没有可翻译条目。');
      return;
    }

    if (!activeAccount) {
      setFeedback('请先在设置中填写 AI 网站和 Key。');
      return;
    }

    setBatchProgress(`正在为当前文件生成 ${visibleRows.length} 条候选`);
    setIsBusy(true);
    try {
      for (let index = 0; index < visibleRows.length; index += 1) {
        const row = visibleRows[index];
        setBatchProgress(`AI 候选 ${index + 1}/${visibleRows.length}: ${row.key}`);
        const draft = buildTranslationPromptDraft(
          row,
          recommendTerms(row, terms, workspaceState.targetLocale, 5),
        );
        const result = await requestAiTranslation({
          account: activeAccount,
          systemPrompt: draft.systemPrompt,
          userPrompt: draft.userPrompt,
        });
        setAiSuggestionsByRow((current) =>
          prependAiAlternative(current, row.id, result.translation, result.notes),
        );
      }

      pushHistory(
        createHistoryItem(
          'ai',
          '生成文件候选译文',
          `${activeDocumentPath || '当前文件'} 已为 ${visibleRows.length} 个条目生成候选译文。`,
        ),
      );
      setFeedback('当前文件已生成候选译文，请在 AI 建议中选择写入。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '当前文件生成候选失败。');
    } finally {
      setIsBusy(false);
      setBatchProgress('');
    }
  }

  async function askAiAboutSelection() {
    if (!activeAccount) {
      setFeedback('请先在设置中填写 AI 网站和 Key。');
      return;
    }
    if (!selectedRows.length) {
      setFeedback('请先勾选一个或多个条目后再对话。');
      return;
    }
    if (!chatInput.trim()) {
      setFeedback('请先输入你希望 AI 分析或讨论的问题。');
      return;
    }

    const question = chatInput.trim();
    const userMessage: ChatMessage = {
      id: crypto.randomUUID(),
      role: 'user',
      content: question,
      createdAt: new Date().toISOString(),
    };
    setChatMessages((current) => [...current, userMessage]);
    setChatInput('');
    setIsBusy(true);

    try {
      const selectedHistoryItems = history.filter(
        (item) => item.rowId && selectedRowIds.includes(item.rowId),
      );
      const slotValues = buildPromptSlotValues({
        rows: selectedRows,
        matchedTerms: chatMatchedTerms,
        historyItems: selectedHistoryItems,
        targetLocale: workspaceState.targetLocale,
        languages: availableLanguages,
      });
      const resolvedBaseSystemPrompt = resolvePromptSlots(promptConfig.chatBasePrompt, slotValues);
      const resolvedPresetSystemPrompt = resolvePromptSlots(
        selectedChatPrompt.prompt,
        slotValues,
      );
      const selectedTermsSummary = chatMatchedTerms.length
        ? chatMatchedTerms.map((term) => `${term.source} => ${term.target}`).join('; ')
        : 'None';
      const selectedEntriesSummary = buildChatContext(selectedRows);
      const systemPrompt = [resolvedBaseSystemPrompt, resolvedPresetSystemPrompt]
        .filter((item) => item.trim())
        .join('\n');
      const userPrompt = [
        `Source locale: ${workspaceState.sourceLocale}`,
        `Target locale: ${workspaceState.targetLocale}`,
        `Conversation style: ${selectedChatPrompt.title}`,
        `Selected glossary terms: ${selectedTermsSummary}`,
        'Selected entries:',
        selectedEntriesSummary,
        'User question:',
        question,
      ].join('\n\n');
      const answer = await requestAiChat({
        account: activeAccount,
        systemPrompt,
        userPrompt,
      });

      setChatMessages((current) => [
        ...current,
        {
          id: crypto.randomUUID(),
          role: 'assistant',
          content: answer,
          createdAt: new Date().toISOString(),
        },
      ]);
      const aiChatDetail: AiChatHistoryDetail = {
        kind: 'chat',
        title: 'AI 对话',
        accountName: activeAccount.name,
        providerLabel: activeProvider.label,
        model: activeAccount.model,
        promptTitle: selectedChatPrompt.title,
        sourceLocale: workspaceState.sourceLocale,
        targetLocale: workspaceState.targetLocale,
        selectedRowIds: selectedRows.map((row) => row.id),
        selectedEntryCount: selectedRows.length,
        selectedEntriesSummary,
        selectedTermsSummary,
        slotValues: PROMPT_SLOT_DEFINITIONS.map((slot) => ({
          token: slot.token,
          label: slot.label,
          value: slotValues[slot.token] || '',
        })),
        baseSystemPrompt: resolvedBaseSystemPrompt,
        presetSystemPrompt: resolvedPresetSystemPrompt,
        systemPrompt,
        userPrompt,
        question,
        answer,
      };
      pushHistory(
        createHistoryItem(
          'ai',
          'AI 对话',
          `已基于 ${selectedRows.length} 个条目与 AI 对话。`,
          {
            aiChatDetail,
          },
        ),
      );
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : 'AI 对话失败。');
    } finally {
      setIsBusy(false);
    }
  }

  async function exportCurrentDocument() {
    if (!activeDocumentPath) {
      setFeedback('请先选择一个文件。');
      return;
    }

    const documentRows = workspaceState.rows.filter(
      (row) => row.filePath === activeDocumentPath,
    );
    if (!documentRows.length) {
      setFeedback('当前文件没有可导出的内容。');
      return;
    }

    const content = JSON.stringify(buildDocumentJson(documentRows, 'target'), null, 2);
    const fileName = activeDocumentPath.split('/').pop() || 'messages.json';

    const blob = new Blob([content], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = fileName;
    anchor.click();
    URL.revokeObjectURL(url);

    if (workspaceHandle && workspaceStatus === 'ready') {
      const exportPath = [
        '.poly-language',
        'exports',
        workspaceState.targetLocale,
        ...splitPath(activeDocumentPath),
      ];
      const folderSnapshot = await captureFolderOperationSnapshot(
        [exportPath.join('/')],
        'export',
      );
      await writeJsonFile(
        workspaceHandle,
        exportPath,
        buildDocumentJson(documentRows, 'target'),
      );
      await refreshWorkspaceFileList(workspaceHandle);
      pushHistory(
        createHistoryItem(
          'export',
          '导出当前文件',
          `${activeDocumentPath} 已导出，并按键名原样匹配。`,
          {
            folderSnapshot,
          },
        ),
      );
    } else {
      pushHistory(
        createHistoryItem(
          'export',
          '导出当前文件',
          `${activeDocumentPath} 已导出，并按键名原样匹配。`,
        ),
      );
    }

    setFeedback(`${activeDocumentPath} 已导出。`);
  }

  function updateAccount(providerId: AiProviderId, patch: Partial<AiAccount>) {
    setAccounts((current) =>
      current.map((account) =>
        account.providerId === providerId ? { ...account, ...patch } : account,
      ),
    );
    setAiConnectionChecks((current) => ({
      ...current,
      [providerId]: {
        status: 'idle',
        message: '尚未测试连接。',
      },
    }));
  }

  function updateActiveAccount(patch: Partial<AiAccount>) {
    if (!activeAccount) {
      return;
    }
    updateAccount(activeAccount.providerId as AiProviderId, patch);
  }

  function setActiveProviderAccount(providerId: AiProviderId) {
    const target = accounts.find((account) => account.providerId === providerId);
    setActiveAccountId(target?.id || providerId);
  }

  function handleModelSelection(nextModel: string) {
    const modelConfig = getModelConfig(nextModel);
    const provider = getProviderConfig(modelConfig.providerId);
    updateAccount(modelConfig.providerId, {
      model: nextModel,
      baseUrl:
        accounts.find((account) => account.providerId === modelConfig.providerId)?.baseUrl ||
        provider.defaultBaseUrl,
    });
    setActiveProviderAccount(modelConfig.providerId);
  }

  function updatePromptPreset(presetId: string, patch: Partial<PromptPreset>) {
    setPromptConfig((current) => ({
      ...current,
      chatPresets: current.chatPresets.map((preset) =>
        preset.id === presetId
          ? {
              ...preset,
              ...patch,
              title: preset.builtIn ? preset.title : truncatePromptTitle(patch.title ?? preset.title),
            }
          : preset,
      ),
    }));
  }

  function openPromptEditor(target: PromptEditorTarget) {
    if (target.type === 'translation') {
      setPromptEditorModal({
        target,
        heading: '翻译默认提示词',
        description: '所有模型和运营商共用这条翻译默认提示词。',
        titleValue: '翻译',
        promptValue: promptConfig.translationPrompt,
        allowCustomTitle: false,
      });
      return;
    }

    if (target.type === 'chat-base') {
      setPromptEditorModal({
        target,
        heading: '对话默认提示词',
        description: '所有“针对已选条目对话”都会先拼接这条默认提示词。',
        titleValue: '默认',
        promptValue: promptConfig.chatBasePrompt,
        allowCustomTitle: false,
      });
      return;
    }

    const preset =
      promptConfig.chatPresets.find((item) => item.id === target.presetId) || null;
    if (!preset) {
      return;
    }

    setPromptEditorModal({
      target,
      heading: `${preset.title} 提示词`,
      description: preset.builtIn
        ? '这个内置选项可修改提示词内容，但标题保持固定。'
        : '自定义选项支持同时修改标题和提示词。',
      titleValue: preset.title,
      promptValue: preset.prompt,
      allowCustomTitle: !preset.builtIn,
    });
  }

  function closePromptEditor() {
    setPromptEditorModal(null);
  }

  function rememberPromptEditorSelection(
    event:
      | ChangeEvent<HTMLTextAreaElement>
      | MouseEvent<HTMLTextAreaElement>
      | SyntheticEvent<HTMLTextAreaElement>,
  ) {
    const target = event.currentTarget;
    promptEditorSelectionRef.current = {
      start: target.selectionStart || 0,
      end: target.selectionEnd || 0,
    };
  }

  function updatePromptEditorDraft(patch: Partial<Pick<PromptEditorModalState, 'titleValue' | 'promptValue'>>) {
    setPromptEditorModal((current) =>
      current
        ? {
            ...current,
            ...patch,
            ...(patch.titleValue !== undefined
              ? { titleValue: truncatePromptTitle(patch.titleValue) }
              : {}),
          }
        : current,
    );
  }

  function insertPromptSlotToken(token: string) {
    if (!promptEditorModal) {
      return;
    }

    const textarea = promptEditorTextareaRef.current;
    const start = textarea?.selectionStart ?? promptEditorSelectionRef.current.start;
    const end = textarea?.selectionEnd ?? promptEditorSelectionRef.current.end;
    const nextPromptValue = [
      promptEditorModal.promptValue.slice(0, start),
      token,
      promptEditorModal.promptValue.slice(end),
    ].join('');
    const nextCursor = start + token.length;

    setPromptEditorModal((current) =>
      current
        ? {
            ...current,
            promptValue: nextPromptValue,
          }
        : current,
    );
    promptEditorSelectionRef.current = { start: nextCursor, end: nextCursor };

    window.setTimeout(() => {
      if (!promptEditorTextareaRef.current) {
        return;
      }
      promptEditorTextareaRef.current.focus();
      promptEditorTextareaRef.current.setSelectionRange(nextCursor, nextCursor);
    }, 0);
  }

  function commitPromptEditor() {
    if (!promptEditorModal) {
      return;
    }

    const promptValue = promptEditorModal.promptValue;
    if (promptEditorModal.target.type === 'translation') {
      setPromptConfig((current) => ({
        ...current,
        translationPrompt: promptValue,
      }));
      setFeedback('翻译默认提示词已更新。');
      setPromptEditorModal(null);
      return;
    }

    if (promptEditorModal.target.type === 'chat-base') {
      setPromptConfig((current) => ({
        ...current,
        chatBasePrompt: promptValue,
      }));
      setFeedback('对话默认提示词已更新。');
      setPromptEditorModal(null);
      return;
    }

    const titleValue = truncatePromptTitle(promptEditorModal.titleValue || '');
    if (!titleValue) {
      setFeedback('自定义配置标题不能为空，且最多 5 个字。');
      return;
    }

    updatePromptPreset(promptEditorModal.target.presetId, {
      title: titleValue,
      prompt: promptValue,
    });
    setFeedback(`${titleValue} 提示词已更新。`);
    setPromptEditorModal(null);
  }

  function addCustomPromptPreset() {
    const nextPreset: PromptPreset = {
      id: crypto.randomUUID(),
      title: '新配置',
      prompt: '',
    };

    setPromptConfig((current) => ({
      ...current,
      chatPresets: [...current.chatPresets, nextPreset],
    }));
    setSelectedChatPromptId(nextPreset.id);
    setPromptEditorModal({
      target: {
        type: 'preset',
        presetId: nextPreset.id,
      },
      heading: '新增自定义配置',
      description: '标题会显示在“针对已选条目对话”里，最多 5 个字。',
      titleValue: nextPreset.title,
      promptValue: nextPreset.prompt,
      allowCustomTitle: true,
    });
  }

  function removeCustomPromptPreset(presetId: string) {
    const preset = promptConfig.chatPresets.find((item) => item.id === presetId);
    if (!preset || preset.builtIn) {
      return;
    }

    setPromptConfig((current) => ({
      ...current,
      chatPresets: current.chatPresets.filter((item) => item.id !== presetId),
    }));
    if (selectedChatPromptId === presetId) {
      setSelectedChatPromptId('default');
    }
    setFeedback(`${preset.title} 已删除。`);
  }

  function openGlossaryLanguageModal() {
    setLanguageDraft({ code: '', label: '' });
    setGlossaryLanguageModalOpen(true);
  }

  function closeGlossaryLanguageModal() {
    setGlossaryLanguageModalOpen(false);
    setLanguageDraft({ code: '', label: '' });
  }

  function copyAccountInterface(sourceProviderId: AiProviderId, targetProviderId: AiProviderId) {
    const source = accounts.find((account) => account.providerId === sourceProviderId);
    const target = accounts.find((account) => account.providerId === targetProviderId);
    if (!source || !target) {
      return;
    }

    updateAccount(targetProviderId, {
      baseUrl: source.baseUrl,
      apiKey: source.apiKey,
    });
    setFeedback(`已将 ${source.name} 的接口地址和密钥复制到 ${target.name}。`);
  }

  async function addCustomLanguage(closeModal = false) {
    const code = languageDraft.code.trim().toLowerCase();
    const label = languageDraft.label.trim();

    if (!code || !label) {
      setFeedback('请填写语言代码和语言名称。');
      return;
    }

    if (!/^[a-z0-9-]+$/i.test(code)) {
      setFeedback('语言代码仅支持字母、数字和连字符。');
      return;
    }

    if (availableLanguages.some((language) => language.code === code)) {
      setFeedback(`${code} 已存在于语言列表中。`);
      return;
    }

    const nextLanguage: LanguageOption = { code, label };
    setWorkspaceState((current) => ({
      ...current,
      customLanguages: mergeLanguageOptions(current.customLanguages, [nextLanguage]),
      languageOrder: [...new Set([...(current.languageOrder || []), code])],
    }));
    setGlossaryVisibleLocales((current) =>
      sortLanguageOptionsByOrder(
        mergeLanguageOptions(
          SUPPORTED_LANGUAGES,
          [...workspaceState.customLanguages, nextLanguage],
        ),
        [...new Set([...(workspaceState.languageOrder || []), code])],
      )
        .map((language) => language.code)
        .filter((localeCode) => current.includes(localeCode) || localeCode === code),
    );
    if (workspaceHandle && workspaceStatus === 'ready') {
      await ensureLocaleFolder(workspaceHandle, code);
      const sourceDocuments = await readLocaleDocuments(
        workspaceHandle,
        workspaceState.sourceLocale,
      );
      await ensureMirroredLocaleDocuments(
        workspaceHandle,
        workspaceState.sourceLocale,
        [code],
        sourceDocuments,
      );
      await refreshWorkspaceFileList(workspaceHandle);
    }
    setLanguageDraft({ code: '', label: '' });
    if (closeModal) {
      setGlossaryLanguageModalOpen(false);
    }
    setFeedback(`${label} (${code}) 已加入语言列表。`);
    pushHistory(
      createHistoryItem('settings', '新增语言', `已新增语言 ${label} (${code})。`),
    );
  }

  function createSingleTranslationRow() {
    const filePath = `${new Date().toISOString().slice(0, 10)}.json`;
    if (singleSelectedEntryId) {
      cleanupBlankCreatedRow(singleSelectedEntryId, 'single');
    }
    const row: TranslationRow = {
      id: crypto.randomUUID(),
      filePath,
      sourceFilePath: filePath,
      key: '',
      source: '',
      target: '',
      status: 'empty',
      updatedAt: new Date().toISOString(),
    };

    setSingleRows((current) => [...current, row]);
    setSingleActiveDocumentPath(filePath);
    setSingleSelectedEntryId(row.id);
    setCreatedTranslationRowIds((current) => [...current, row.id]);
    setSelectedRowIds([]);
    setSearch('');
    setTranslationFilter('all');
    pushHistory(
      createHistoryItem('edit', '新增字符串翻译条目', `${filePath} 已新增 1 条待处理内容。`, {
        rowId: row.id,
        filePath,
      }),
    );
    setFeedback('已新增字符串翻译条目。');
  }

  function openSingleImportModal(row: TranslationRow) {
    if (!requireWorkspace('导入字符串翻译条目')) {
      return;
    }
    if (!workspaceDocuments.length) {
      setFeedback('当前还没有可导入的多语言 JSON 文件。');
      return;
    }

    setSingleImportModal({
      rowId: row.id,
      targetFilePath: workspaceState.activeDocumentPath || workspaceDocuments[0].filePath,
      conflict: false,
    });
  }

  function submitSingleImport(overwrite = false) {
    if (!singleImportModal) {
      return;
    }

    const row = singleRows.find((item) => item.id === singleImportModal.rowId) || null;
    if (!row) {
      setSingleImportModal(null);
      return;
    }
    if (!row.key.trim()) {
      setFeedback('请先填写 key 再导入。');
      return;
    }
    if (!row.source.trim()) {
      setFeedback('请先填写原文再导入。');
      return;
    }

    const hasConflict = workspaceState.rows.some(
      (item) =>
        item.filePath === singleImportModal.targetFilePath && item.key === row.key.trim(),
    );

    if (hasConflict && !overwrite) {
      setSingleImportModal((current) => (current ? { ...current, conflict: true } : current));
      return;
    }

    const nextRowId =
      workspaceState.rows.find(
        (item) =>
          item.filePath === singleImportModal.targetFilePath && item.key === row.key.trim(),
      )?.id || crypto.randomUUID();
    const nextTarget =
      workspaceState.targetLocale === workspaceState.sourceLocale ? row.source : row.target;
    const nextStatus: TranslationStatus = nextTarget.trim() ? 'edited' : 'empty';
    const nextRows = workspaceState.rows.some((item) => item.id === nextRowId)
      ? workspaceState.rows.map((item) =>
          item.id === nextRowId
            ? {
                ...item,
                key: row.key.trim(),
                source: row.source,
                target: nextTarget,
                filePath: singleImportModal.targetFilePath,
                sourceFilePath: singleImportModal.targetFilePath,
                status: nextStatus,
                updatedAt: new Date().toISOString(),
              }
            : item,
        )
      : [
          ...workspaceState.rows,
          {
            id: nextRowId,
            key: row.key.trim(),
            source: row.source,
            target: nextTarget,
            filePath: singleImportModal.targetFilePath,
            sourceFilePath: singleImportModal.targetFilePath,
            status: nextStatus,
            updatedAt: new Date().toISOString(),
          },
        ];

    setWorkspaceState((current) => ({
      ...current,
      rows: nextRows,
      activeDocumentPath: singleImportModal.targetFilePath,
      selectedEntryId: nextRowId,
    }));
    setPage('documentTranslation');
    setSingleImportModal(null);
    pushHistory(
      createHistoryItem(
        'import',
        '导入字符串翻译条目',
        `${row.key.trim()} 已导入到 ${singleImportModal.targetFilePath}${hasConflict ? '（覆盖）' : ''}。`,
      ),
    );
    setFeedback('字符串翻译条目已导入到多语言文件。');
  }

  function addGlossaryTerm() {
    const item: TermItem = {
      id: crypto.randomUUID(),
      source: '',
      targets: {},
      note: '',
      updatedAt: new Date().toISOString(),
      usageCount: 0,
    };
    setTerms((current) => [item, ...current]);
  }

  function saveRowsToGlossary() {
    const baseRows = selectedRows.length
      ? selectedRows
      : selectedEntry
        ? [selectedEntry]
        : [];

    if (!baseRows.length) {
      setFeedback('请先勾选条目，或先选中当前条目。');
      return;
    }

    const rowsToStore = Array.from(
      baseRows.reduce((result, row) => {
        const sourceText = row.source.trim();
        if (!sourceText) {
          return result;
        }

        const sourceKey = sourceText.toLowerCase();
        const existing = result.get(sourceKey);
        const shouldReplace =
          !existing ||
          (!existing.target.trim() && row.target.trim()) ||
          (existing.target.trim() === row.target.trim() &&
            existing.updatedAt !== null &&
            row.updatedAt !== null &&
            new Date(row.updatedAt).getTime() > new Date(existing.updatedAt).getTime());

        if (shouldReplace) {
          result.set(sourceKey, row);
        }

        return result;
      }, new Map<string, TranslationRow>()),
    ).map(([, row]) => row);

    if (!rowsToStore.length) {
      setFeedback('所选条目缺少原文，暂时无法存入术语库。');
      return;
    }

    const now = new Date().toISOString();
    const sourceLocale = workspaceState.sourceLocale;
    const targetLocale = workspaceState.targetLocale;
    const affectedTermIds: string[] = [];
    const historyItems: HistoryItem[] = [];
    let insertedCount = 0;
    let updatedCount = 0;

    const nextExistingTerms = [...terms];
    const newTerms: TermItem[] = [];
    const termIndexBySource = new Map<string, number>();

    nextExistingTerms.forEach((term, index) => {
      const sourceKey = term.source.trim().toLowerCase();
      if (sourceKey) {
        termIndexBySource.set(sourceKey, index);
      }
    });

    rowsToStore.forEach((row) => {
      const sourceText = row.source.trim();
      const targetText = row.target.trim();
      const sourceKey = sourceText.toLowerCase();
      const existingIndex = termIndexBySource.get(sourceKey);

      historyItems.push(
        createHistoryItem(
          'term',
          '存入术语库',
          `${row.key}: ${sourceText} -> ${targetText || '空'}`,
          {
            rowId: row.id,
            filePath: row.filePath,
          },
        ),
      );

      if (existingIndex === undefined) {
        const nextTargets: Record<string, string> = {
          [sourceLocale]: sourceText,
        };

        if (targetLocale !== sourceLocale && targetText) {
          nextTargets[targetLocale] = targetText;
        }

        const nextTerm: TermItem = {
          id: crypto.randomUUID(),
          source: sourceText,
          targets: nextTargets,
          note: '',
          updatedAt: now,
          usageCount: 1,
        };

        newTerms.push(nextTerm);
        affectedTermIds.push(nextTerm.id);
        insertedCount += 1;
        return;
      }

      const existingTerm = nextExistingTerms[existingIndex];
      const nextTargets = {
        ...existingTerm.targets,
        [sourceLocale]: sourceText,
      };

      if (targetLocale !== sourceLocale && (targetText || !(targetLocale in nextTargets))) {
        nextTargets[targetLocale] = targetText;
      }

      nextExistingTerms[existingIndex] = {
        ...existingTerm,
        source: sourceText,
        targets: nextTargets,
        updatedAt: now,
        usageCount: existingTerm.usageCount + 1,
      };

      affectedTermIds.push(existingTerm.id);
      updatedCount += 1;
    });

    setTerms([...newTerms, ...nextExistingTerms]);

    if (historyItems.length) {
      setHistory((current) => [...historyItems.reverse(), ...current]);
    }

    if (affectedTermIds[0]) {
      setFocusedTermId(affectedTermIds[0]);
    }

    setFeedback(
      `已将 ${rowsToStore.length} 条目存入术语库，新增 ${insertedCount} 条，更新 ${updatedCount} 条。`,
    );
  }

  function updateGlossaryTerm(
    termId: string,
    patch: Partial<Pick<TermItem, 'source'>> & {
      localeCode?: string;
      localizedTarget?: string;
    },
  ) {
    setTerms((current) =>
      current.map((term) =>
        term.id === termId
          ? {
              ...term,
              ...(patch.source !== undefined ? { source: patch.source } : {}),
              ...(patch.localizedTarget !== undefined && patch.localeCode
                ? {
                    targets: {
                      ...term.targets,
                      [patch.localeCode]: patch.localizedTarget,
                    },
                  }
                : {}),
              updatedAt: new Date().toISOString(),
            }
          : term,
      ),
    );
  }

  function requestRemoveGlossaryTerm(term: TermItem) {
    setPendingGlossaryDelete({
      id: term.id,
      source: term.source.trim() || '未命名术语',
    });
  }

  function confirmRemoveGlossaryTerm() {
    if (!pendingGlossaryDelete) {
      return;
    }

    const targetTerm =
      terms.find((term) => term.id === pendingGlossaryDelete.id) || null;
    if (!targetTerm) {
      setPendingGlossaryDelete(null);
      return;
    }

    setTerms((current) =>
      current.filter((term) => term.id !== pendingGlossaryDelete.id),
    );
    setFocusedTermId((current) =>
      current === pendingGlossaryDelete.id ? null : current,
    );
    pushHistory(
      createHistoryItem(
        'term',
        '删除术语',
        `${targetTerm.source.trim() || '未命名术语'} 已从术语库删除。`,
      ),
    );
    setFeedback('术语已删除。');
    setPendingGlossaryDelete(null);
  }

  function toggleRecommendedTerm(termId: string) {
    setSelectedRecommendedTermIds((current) =>
      current.includes(termId)
        ? current.filter((id) => id !== termId)
        : [...current, termId],
    );
  }

  function selectAllRecommendedTerms() {
    setSelectedRecommendedTermIds(recommendedTerms.map((term) => term.id));
  }

  function clearRecommendedTerms() {
    setSelectedRecommendedTermIds([]);
  }

  async function generateCurrentAiAlternatives() {
    if (!selectedEntry) {
      setFeedback('请先选中一个条目。');
      return;
    }
    if (!activeAccount) {
      setFeedback('请先在设置中填写 AI 网站和 Key。');
      return;
    }

    const matchedTerms =
      selectedRecommendedTerms.length > 0
        ? selectedRecommendedTerms
        : recommendedTerms;
    const draft = buildTranslationPromptDraft(selectedEntry, matchedTerms);

    setIsBusy(true);
    try {
      const result = await requestAiAlternatives({
        account: activeAccount,
        systemPrompt: draft.systemPrompt,
        userPrompt: draft.userPrompt,
      });
      setAiSuggestionsByRow((current) => ({
        ...current,
        [selectedEntry.id]: {
          alternatives: result.alternatives,
          notes: result.notes,
        },
      }));
      const aiChatDetail: AiChatHistoryDetail = {
        kind: 'alternatives',
        title: '生成候选译文',
        accountName: activeAccount.name,
        providerLabel: activeProvider.label,
        model: activeAccount.model,
        promptTitle: '候选译文',
        sourceLocale: workspaceState.sourceLocale,
        targetLocale: workspaceState.targetLocale,
        selectedRowIds: [selectedEntry.id],
        selectedEntryCount: 1,
        selectedEntriesSummary: buildChatContext([selectedEntry]),
        selectedTermsSummary: matchedTerms.length
          ? matchedTerms.map((term) => `${term.source} => ${term.target}`).join('; ')
          : 'None',
        slotValues: PROMPT_SLOT_DEFINITIONS.map((slot) => ({
          token: slot.token,
          label: slot.label,
          value: draft.slotValues?.[slot.token] || '',
        })),
        baseSystemPrompt: draft.systemPrompt,
        presetSystemPrompt: '',
        systemPrompt: draft.systemPrompt,
        userPrompt: draft.userPrompt,
        question: `为 ${selectedEntry.filePath} / ${selectedEntry.key || '(未命名 key)'} 生成 3 个候选译文。`,
        answer: result.alternatives
          .map((alternative, index) => `${index + 1}. ${alternative}`)
          .join('\n\n'),
        notes: result.notes,
        alternatives: result.alternatives,
      };
      pushHistory(
        createHistoryItem(
          'ai',
          '生成候选译文',
          `${selectedEntry.filePath} / ${selectedEntry.key} 已生成 ${result.alternatives.length} 条候选建议。`,
          {
            aiChatDetail,
          },
        ),
      );
      setFeedback('已生成当前条目的候选译文。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '生成候选译文失败。');
    } finally {
      setIsBusy(false);
    }
  }

  function applyAlternativeTranslation(value: string) {
    if (!selectedEntry) {
      return;
    }

    const previousTargetValue = selectedEntry.target;
    const previousStatus = selectedEntry.status;
    setTargetDraft(value);
    updateRowValue(selectedEntry.id, 'target', value, 'edited');
    pushHistory(
      createHistoryItem(
        'edit',
        '采用候选译文',
        `${selectedEntry.key}: ${previousTargetValue || '空'} -> ${value || '空'}`,
        {
          rowId: selectedEntry.id,
          filePath: selectedEntry.filePath,
          previousTargetValue,
          targetValue: value,
          previousStatus,
          nextStatus: 'edited',
        },
      ),
    );
    setFeedback('候选译文已写入当前条目。');
  }

  async function translateCurrentDocumentSuggestions() {
    if (!activeDocumentPath) {
      setFeedback('请先选择一个文件。');
      return;
    }
    if (!activeAccount) {
      setFeedback('请先在设置中填写 AI 网站和 Key。');
      return;
    }

    const rowsToTranslate = workspaceState.rows.filter(
      (row) => row.filePath === activeDocumentPath && !row.target.trim(),
    );
    if (!rowsToTranslate.length) {
      setFeedback('当前文件没有未翻译条目。');
      return;
    }

    setBatchProgress(`正在为当前文件生成 ${rowsToTranslate.length} 条建议`);
    setIsBusy(true);
    const nextSuggestions: BatchSuggestion[] = [];

    try {
      for (let index = 0; index < rowsToTranslate.length; index += 1) {
        const row = rowsToTranslate[index];
        setBatchProgress(`生成建议 ${index + 1}/${rowsToTranslate.length}: ${row.key}`);
        const draft = buildTranslationPromptDraft(
          row,
          recommendTerms(row, terms, workspaceState.targetLocale, 5),
        );
        const result = await requestAiTranslation({
          account: activeAccount,
          systemPrompt: draft.systemPrompt,
          userPrompt: draft.userPrompt,
        });
        nextSuggestions.push({
          rowId: row.id,
          key: row.key,
          filePath: row.filePath,
          translation: result.translation,
        });
      }

      setBatchSuggestions(nextSuggestions);
      pushHistory(
        createHistoryItem(
          'ai',
          '批量生成文件建议',
          `${activeDocumentPath} 已生成 ${nextSuggestions.length} 条待写入建议。`,
        ),
      );
      setFeedback('当前文件的未翻译条目已生成建议，可逐条写入。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '批量生成建议失败。');
    } finally {
      setIsBusy(false);
      setBatchProgress('');
    }
  }

  function applyBatchSuggestion(rowId: string, value: string) {
    const row = workspaceState.rows.find((item) => item.id === rowId) || null;
    updateRowValue(rowId, 'target', value, 'edited');
    setBatchSuggestions((current) => current.filter((item) => item.rowId !== rowId));
    pushHistory(
      createHistoryItem(
        'edit',
        '写入批量建议',
        `${row?.key || '当前条目'}: ${row?.target || '空'} -> ${value || '空'}`,
        {
          rowId,
          filePath: row?.filePath,
          previousTargetValue: row?.target,
          targetValue: value,
          previousStatus: row?.status,
          nextStatus: 'edited',
        },
      ),
    );
    setFeedback('建议已写入译文列。');
  }

  function clearBatchSuggestion(rowId: string) {
    setBatchSuggestions((current) => current.filter((item) => item.rowId !== rowId));
  }

  function clearAllBatchSuggestions() {
    setBatchSuggestions([]);
  }

  function toggleGlossaryLocale(localeCode: string) {
    setGlossaryVisibleLocales((current) => {
      if (current.includes(localeCode)) {
        const next = current.filter((code) => code !== localeCode);
        return next.length ? next : [localeCode];
      }
      return availableLanguages
        .map((language) => language.code)
        .filter((code) => current.includes(code) || code === localeCode);
    });
  }

  function moveLanguageDisplayOrder(localeCode: string, direction: 'up' | 'down') {
    const currentOrder = availableLanguages.map((language) => language.code);
    const currentIndex = currentOrder.indexOf(localeCode);
    if (currentIndex < 0) {
      return;
    }

    const targetIndex = direction === 'up' ? currentIndex - 1 : currentIndex + 1;
    if (targetIndex < 0 || targetIndex >= currentOrder.length) {
      return;
    }

    const nextOrder = [...currentOrder];
    [nextOrder[currentIndex], nextOrder[targetIndex]] = [
      nextOrder[targetIndex],
      nextOrder[currentIndex],
    ];

    setWorkspaceState((current) => ({
      ...current,
      languageOrder: nextOrder,
    }));
    setGlossaryVisibleLocales((current) => {
      const currentSet = new Set(current);
      const nextVisible = nextOrder.filter((code) => currentSet.has(code));
      return nextVisible.length ? nextVisible : nextOrder;
    });
    pushHistory(
      createHistoryItem(
        'settings',
        '调整语言顺序',
        `${getLanguageLabel(localeCode, availableLanguages)} 已${direction === 'up' ? '上移' : '下移'}。`,
      ),
    );
  }

  async function handleGlossaryImport(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0] || null;
    event.target.value = '';
    if (!file) {
      return;
    }

    try {
      const importedRows = await importGlossaryWorkbook(file);
      setTerms((current) => {
        const bySource = new Map(
          current.map((term) => [term.source.trim().toLowerCase(), term]),
        );

        importedRows.forEach((row) => {
          const key = row.source.trim().toLowerCase();
          const existing = bySource.get(key);
          if (existing) {
            bySource.set(key, {
              ...existing,
              source: row.source,
              targets: {
                ...existing.targets,
                ...row.targets,
              },
              updatedAt: new Date().toISOString(),
            });
            return;
          }

          bySource.set(key, {
            id: crypto.randomUUID(),
            source: row.source,
            targets: row.targets,
            note: '',
            updatedAt: new Date().toISOString(),
            usageCount: 0,
          });
        });

        return [...bySource.values()];
      });

      pushHistory(
        createHistoryItem(
          'term',
          '导入术语表',
          `${file.name} 已导入，共 ${importedRows.length} 条术语。`,
        ),
      );
      setFeedback('术语表导入完成。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '导入术语表失败。');
    }
  }

  function handleGlossaryExport() {
    exportGlossaryWorkbook(terms, glossaryVisibleLocales, availableLanguages);
    pushHistory(
      createHistoryItem(
        'term',
        '导出术语表',
        `已导出 ${terms.length} 条术语到表格文件。`,
      ),
    );
    setFeedback('术语表已导出。');
  }

  function renderTranslationPage(mode: 'document' | 'single') {
    const isSingleMode = mode === 'single';
    const activeDocumentLabel = activeDocumentPath?.split('/').pop() || '未选择文件';
    const selectedLengthText = selectedEntry
      ? getLengthSummary(selectedEntry.source, targetDraft)
      : '-- / --';
    const selectedLengthTone = selectedEntry
      ? getLengthTone(selectedEntry.source, targetDraft)
      : 'empty';
    const addRowDisabled = !isSingleMode && !activeDocumentPath;
    const addRowDetail = isSingleMode
      ? '在今日字符串翻译文件中追加一条可编辑内容'
      : activeDocumentPath
        ? `在 ${activeDocumentLabel} 中新增一条可编辑内容`
        : '请先选择一个 JSON 文件';
    const persistFooterDisabled = !activeDocumentPath;
    const persistFooterDetail = !activeDocumentPath
      ? '请先选择一个文件'
      : workspaceStatus === 'ready'
        ? `把 ${activeDocumentLabel} 立即写入工作文件夹`
        : `连接工作文件夹后写入 ${activeDocumentLabel}`;
    const handleAddRowAction = () => {
      if (addRowDisabled) {
        return;
      }
      if (isSingleMode) {
        createSingleTranslationRow();
        return;
      }
      createDocumentTranslationRow();
    };
    const handlePersistFooterAction = () => {
      if (persistFooterDisabled) {
        return;
      }
      void persistCurrentDocument();
    };

    const renderTree = (nodes: FileTreeNode[], depth = 0): ReactNode[] =>
      nodes.flatMap((node) => {
        if (node.kind === 'folder') {
          return [
            <div
              key={node.id}
              className="tree-node tree-folder"
              style={{ paddingLeft: `${depth * 16 + 10}px` }}
            >
              <span className="tree-icon" aria-hidden="true">
                <FolderShapeIcon className="tree-icon-svg" />
              </span>
              <strong>{node.name}</strong>
              <button
                className="tree-more-button"
                onClick={() => openWorkspacePanel()}
                title="更多操作"
                aria-label="更多操作"
              >
                ⋯
              </button>
            </div>,
            ...renderTree(node.children, depth + 1),
          ];
        }

        return [
          <button
            key={node.id}
            className={`tree-node tree-file ${
              activeDocumentPath === node.path ? 'active' : ''
            }`}
            style={{ paddingLeft: `${depth * 16 + 10}px` }}
            onClick={() => selectDocument(node.path)}
          >
            <span className="tree-icon" aria-hidden="true">
              <FileShapeIcon className="tree-icon-svg" />
            </span>
            <span className="tree-file-name">{node.name}</span>
            <span className="tree-file-actions">
              <button
                className="tree-more-button"
                onClick={(event) => {
                  event.stopPropagation();
                  openWorkspacePanel();
                }}
                title="更多操作"
                aria-label="更多操作"
              >
                ⋯
              </button>
            </span>
          </button>,
        ];
      });

    return (
      <main
        className={`workspace-layout translation-page ${
          isSingleMode ? 'single-mode' : 'document-mode'
        } ${isDocsPanelCollapsed ? 'docs-panel-collapsed' : ''}`}
      >
        <section className={`panel docs-panel ${isDocsPanelCollapsed ? 'collapsed' : ''}`}>
          <div className={`panel-head docs-panel-head ${isDocsPanelCollapsed ? 'collapsed' : ''}`}>
            {isDocsPanelCollapsed ? (
              <button
                className="secondary docs-panel-rail-toggle"
                onClick={() => setIsDocsPanelCollapsed(false)}
                title="展开文件夹树与历史记录"
                aria-label="展开文件夹树与历史记录"
              >
                <span className="docs-panel-rail-icon" aria-hidden="true">
                  ›
                </span>
                <span className="docs-panel-rail-label">文件树 / 历史</span>
              </button>
            ) : (
              <>
                <div>
                  <h3 className="section-title">
                    文件夹树与历史记录
                    <InfoHint text="上方支持上传文件、上传文件夹、选择工作文件夹和下载；中间显示文件夹树；下方可展开查看最近历史记录。" />
                  </h3>
                </div>
                <button
                  className="secondary mini-button docs-panel-toggle"
                  onClick={() => setIsDocsPanelCollapsed(true)}
                >
                  收起
                </button>
              </>
            )}
          </div>

          {!isDocsPanelCollapsed ? (
            <>
              <div className="stack-card">
                {isSingleMode ? (
                  <>
                    <div className="target-locale-row">
                      <span>目标语言</span>
                      <div className="locale-display compact-locale-display">
                        {getLanguageLabel(workspaceState.targetLocale, availableLanguages)}
                      </div>
                      <button
                        className="secondary icon-only-button compact-folder-button"
                        onClick={() => openWorkspacePanel()}
                        title="选择工作文件夹"
                        aria-label="选择工作文件夹"
                      >
                        <FolderShapeIcon className="button-icon-svg" />
                      </button>
                    </div>
                  </>
                ) : (
                  <>
                    <div className="target-locale-row">
                      <span>目标语言</span>
                      <select
                        value={workspaceState.targetLocale}
                        onChange={(event) => {
                          void handleTargetLocaleChange(event.target.value);
                        }}
                      >
                        {workspaceTargetLocales.map((localeCode) => (
                          <option key={localeCode} value={localeCode}>
                            {getLanguageLabel(localeCode, availableLanguages)}
                          </option>
                        ))}
                      </select>
                    </div>

                    <div className="translation-upload-bar">
                      <div className="button-row upload-actions upload-actions-column">
                        <button
                          className="secondary"
                          onClick={() => openUploadModal('file')}
                        >
                          上传文件
                        </button>
                        <button
                          className="secondary"
                          onClick={() => openUploadModal('folder')}
                        >
                          上传文件夹
                        </button>
                        <button
                          className="secondary icon-only-button"
                          onClick={() => openWorkspacePanel()}
                          title="选择工作文件夹"
                          aria-label="选择工作文件夹"
                        >
                          <FolderShapeIcon className="button-icon-svg" />
                        </button>
                        <button
                          className="secondary icon-only-button"
                          onClick={() => void exportCurrentDocument()}
                          title="下载当前文件"
                          aria-label="下载当前文件"
                        >
                          ↓
                        </button>
                      </div>
                    </div>

                    <input
                      ref={uploadFileInputRef}
                      className="hidden-input"
                      type="file"
                      accept=".json,application/json"
                      multiple
                      onChange={(event) => void handleFileImport(event)}
                    />
                    <input
                      ref={uploadFolderInputRef}
                      className="hidden-input"
                      type="file"
                      accept=".json,application/json"
                      onChange={(event) => void handleFolderImport(event)}
                      {...folderInputProps}
                    />
                  </>
                )}
              </div>

              <div className="docs-panel-scroll">
                <div className="document-tree">
                  {translationDocuments.length === 0 ? (
                    <div className="empty-state compact">
                      <p>
                        {isSingleMode
                          ? '当前还没有字符串翻译日期文件，点击上方紫色新增条目行即可新建。'
                          : '连接工作文件夹后，这里显示当前目标语言文件夹下的 JSON 文件。'}
                      </p>
                    </div>
                  ) : (
                    renderTree(fileTree)
                  )}
                </div>

                <div className="history-block inline-history-block">
                  <button
                    className="secondary history-inline-toggle"
                    onClick={() => setHistoryExpanded((current) => !current)}
                  >
                    <span className="history-inline-heading">
                      历史记录
                      <InfoHint text="只展示当前选中条目的历史记录；默认只显示一条摘要，展开后会在下方列出全部记录。" />
                    </span>
                    <span className="history-inline-summary">
                      {!selectedEntry
                        ? '点击一个条目后，这里会显示该条目的历史记录。'
                        : selectedEntryHistory[0]
                          ? `${selectedEntryHistory[0].title} · ${selectedEntryHistory[0].detail}`
                          : '当前条目还没有历史记录。'}
                    </span>
                    <span className="history-inline-state">
                      {historyExpanded ? '收起' : '展开'}
                    </span>
                  </button>

                  {historyExpanded ? (
                    <div className="history-list compact-history-list side-history-list">
                      {selectedEntryHistory.map((item) => (
                        <button
                          key={item.id}
                          className={`history-card history-action-card ${
                            isHistoryRevertible(item) ? 'revertible' : ''
                          }`}
                          onClick={() => {
                            if (isHistoryRevertible(item)) {
                              setPendingHistoryRevert(item);
                            }
                          }}
                          disabled={!isHistoryRevertible(item)}
                        >
                          <strong>{item.title}</strong>
                          <p>{item.detail}</p>
                          <small className="muted">{formatTime(item.createdAt)}</small>
                        </button>
                      ))}
                      {!selectedEntry ? (
                        <p className="muted">点击一个条目后，这里会显示该条目的历史记录。</p>
                      ) : selectedEntryHistory.length === 0 ? (
                        <p className="muted">当前条目还没有历史记录。</p>
                      ) : null}
                    </div>
                  ) : null}
                </div>
              </div>
            </>
          ) : null}
        </section>

        <section className="panel compare-panel">
          <div className="panel-head">
            <div>
              <h3 className="section-title">
                {isSingleMode ? '字符串翻译' : '文件翻译'}
                <InfoHint
                  text={
                    isSingleMode
                      ? '聚焦当前条目的源文案、目标文案和提示词编辑。'
                      : '聚焦当前 JSON 文件的搜索、筛选、批量选择和批量翻译。'
                  }
                />
              </h3>
              {!isSingleMode ? <p className="panel-caption">{activeDocumentLabel}</p> : null}
            </div>
            <div className="button-row compact-row">
              <button
                className="secondary"
                onClick={selectAllVisibleRows}
                disabled={!visibleRows.length}
              >
                全选
              </button>
              <button
                className="secondary"
                onClick={clearSelectedRows}
                disabled={!selectedRowIds.length}
              >
                清空
              </button>
              <label className="field inline-select compact-toolbar-field">
                <span>排序</span>
                <select
                  value={translationSort}
                  onChange={(event) =>
                    setTranslationSort(event.target.value as TranslationSort)
                  }
                >
                  {TRANSLATION_SORT_OPTIONS.map((option) => (
                    <option key={option.value} value={option.value}>
                      {option.label}
                    </option>
                  ))}
                </select>
              </label>
              <button
                className="secondary"
                onClick={() => void translateSelectedRows()}
                disabled={!selectedRows.length || isBusy || isOriginalTargetMode}
              >
                翻译已选
              </button>
              <button
                className="secondary"
                onClick={saveRowsToGlossary}
                disabled={!selectedRows.length && !selectedEntry}
              >
                存入术语库
              </button>
              <button
                className="secondary"
                onClick={() => void translateVisibleRows()}
                disabled={!visibleRows.length || isBusy || isOriginalTargetMode}
              >
                翻译当前文件
              </button>
            </div>
          </div>

          <div className={`status-strip ${isSingleMode ? '' : 'document-status-strip'}`}>
            <span>{feedback}</span>
            <span>
              {lastSavedAt ? `最近保存：${formatTime(lastSavedAt)}` : '尚未写入工作区'}
            </span>
          </div>
          {batchProgress ? <div className="batch-progress">{batchProgress}</div> : null}
          <div className="document-workbench">
            <div className="document-toolbar">
              <label className="field inline-search document-search-field">
                <span>在文件内搜索</span>
                <input
                  type="search"
                  value={search}
                  onChange={(event) => setSearch(event.target.value)}
                  placeholder="检索当前文件中的原文、译文和键名"
                />
              </label>
              <label className="field compact-field document-filter-field">
                <span>筛选</span>
                <select
                  value={translationFilter}
                  onChange={(event) =>
                    setTranslationFilter(event.target.value as TranslationFilter)
                  }
                >
                  <option value="all">全部</option>
                  <option value="empty">未翻译</option>
                  <option value="normal">正常</option>
                  <option value="pending">待定</option>
                  <option value="confirmed">已确定</option>
                </select>
              </label>
              <label className="field document-status-field">
                <span>状态</span>
                <div className="document-status-tools" aria-label="状态操作">
                  <button
                    className="secondary status-swatch-button normal"
                    onClick={() => applyReviewStatusToSelection('normal')}
                    title="标记为正常"
                    aria-label="标记为正常"
                    disabled={!selectedRowIds.length && !selectedEntry}
                  >
                    <span className="status-swatch" />
                  </button>
                  <button
                    className="secondary status-swatch-button pending"
                    onClick={() => applyReviewStatusToSelection('pending')}
                    title="标记为待定"
                    aria-label="标记为待定"
                    disabled={!selectedRowIds.length && !selectedEntry}
                  >
                    <span className="status-swatch" />
                  </button>
                  <button
                    className="secondary status-swatch-button confirmed"
                    onClick={() => applyReviewStatusToSelection('confirmed')}
                    title="标记为已定"
                    aria-label="标记为已定"
                    disabled={!selectedRowIds.length && !selectedEntry}
                  >
                    <span className="status-swatch" />
                  </button>
                </div>
              </label>
              <label className="field compact-metric-field">
                <span>字符对照</span>
                <div
                  className={`document-toolbar-chip document-length-chip ${selectedLengthTone}`}
                >
                  <strong>{selectedLengthText}</strong>
                </div>
              </label>
              <label className="field compact-metric-field">
                <span>已选 / 可见</span>
                <div className="document-toolbar-chip document-count-chip">
                  <strong>{`${selectedRowIds.length} / ${visibleRows.length}`}</strong>
                </div>
              </label>
              <label className="field undo-field">
                <span>撤回</span>
                <button
                  className="secondary document-undo-button icon-only-toolbar-button"
                  onClick={undoLastChange}
                  disabled={!undoStack.length}
                  title="撤回"
                  aria-label="撤回"
                >
                  ↶
                </button>
              </label>
            </div>

            <div className="document-table-shell">
              <div className="document-table-header">
                <label
                  className={`document-table-select-all ${!visibleRows.length ? 'disabled' : ''}`}
                  title={visibleRows.length ? '全选当前列表' : '当前没有可选条目'}
                >
                  <input
                    type="checkbox"
                    checked={allVisibleRowsSelected}
                    disabled={!visibleRows.length}
                    aria-label="全选当前列表"
                    aria-checked={someVisibleRowsSelected ? 'mixed' : allVisibleRowsSelected}
                    ref={(node) => {
                      if (node) {
                        node.indeterminate = someVisibleRowsSelected;
                      }
                    }}
                    onChange={(event) => {
                      if (event.target.checked) {
                        selectAllVisibleRows();
                        return;
                      }
                      clearSelectedRows();
                    }}
                  />
                  <span>全选</span>
                </label>
                <span className="document-table-heading">
                  {isSingleMode ? '原文 / key' : '源字符串'}
                </span>
                <span className="document-table-heading">译文</span>
              </div>
              <div
                className={`document-table-create-row ${addRowDisabled ? 'disabled' : ''}`}
                role={addRowDisabled ? undefined : 'button'}
                tabIndex={addRowDisabled ? -1 : 0}
                aria-disabled={addRowDisabled}
                aria-label={addRowDetail}
                title={addRowDetail}
                onClick={handleAddRowAction}
                onKeyDown={(event) => {
                  if (addRowDisabled) {
                    return;
                  }
                  if (event.key === 'Enter' || event.key === ' ') {
                    event.preventDefault();
                    handleAddRowAction();
                  }
                }}
              >
                <span className="document-table-create-icon" aria-hidden="true">
                  ＋
                </span>
              </div>

              <div className="document-table-body">
                {visibleRows.length === 0 ? (
                  <div className="empty-state compact document-table-empty">
                        <p>
                          {isSingleMode
                        ? '点击上方紫色新增条目行后，这里会按日期文件展示字符串翻译内容。'
                        : '选择一个 JSON 文件后，这里会按条目展示源文案和目标文案。'}
                        </p>
                  </div>
                ) : (
                  visibleRows.map((row) => {
                    const statusMeta = getRowStatusMeta(row.status, row.target);
                    const suggestion = batchSuggestionMap.get(row.id);
                    const isInlineEditableRow =
                      isSingleMode || editableDocumentRowIds.includes(row.id);

                    return (
                      <div
                        id={`entry-${row.id}`}
                        key={row.id}
                        className={`document-table-row ${
                          selectedEntry?.id === row.id ? 'active' : ''
                        }`}
                        onClick={() => selectRow(row.id)}
                      >
                        <div
                          className="document-row-select"
                          onClick={(event) => event.stopPropagation()}
                        >
                          <span
                            className={`document-row-indicator ${statusMeta.displayStatus}`}
                          />
                          <input
                            type="checkbox"
                            checked={selectedRowIds.includes(row.id)}
                            onChange={() => toggleRowSelection(row.id)}
                          />
                        </div>

                        <div className="document-row-source">
                          {isInlineEditableRow ? (
                            <>
                              <textarea
                                className="document-source-input"
                                rows={estimateWorkbenchTextareaRows(row.source, row.target)}
                                value={row.source}
                                placeholder="输入原文"
                                onClick={(event) => event.stopPropagation()}
                                onChange={(event) =>
                                  updateRowValue(row.id, 'source', event.target.value)
                                }
                              />
                              <input
                                className="document-key-input"
                                value={row.key}
                                placeholder="输入 key"
                                onClick={(event) => event.stopPropagation()}
                                onChange={(event) => updateRowKey(row.id, event.target.value)}
                              />
                            </>
                          ) : (
                            <>
                              <p className="document-row-value">
                                {row.source || '暂无源文案'}
                              </p>
                              <small className="document-row-key">{row.key}</small>
                            </>
                          )}
                        </div>

                        <div className="document-row-target">
                          <div
                            className={`document-target-editor ${
                              isSingleMode ? 'single-target-editor' : ''
                            }`}
                          >
                            <textarea
                              className={`document-target-input ${statusMeta.displayStatus}`}
                              rows={estimateWorkbenchTextareaRows(row.source, row.target)}
                              value={row.target}
                              placeholder={
                                !isSingleMode && isOriginalTargetMode
                                  ? '原文模式下可直接修改文案'
                                  : '输入译文'
                              }
                              onClick={(event) => event.stopPropagation()}
                              onFocus={() => {
                                selectRow(row.id);
                                beginTargetEdit(row);
                              }}
                              onBlur={() => commitTargetEdit(row.id)}
                              onChange={(event) =>
                                updateRowValue(row.id, 'target', event.target.value)
                              }
                            />
                            <button
                              className="secondary document-copy-button"
                              onClick={(event) => {
                                event.stopPropagation();
                                void copyTargetText(row);
                              }}
                              title="复制译文"
                              aria-label="复制译文"
                            >
                              ⧉
                            </button>
                            {isSingleMode ? (
                              <button
                                className="secondary document-import-button"
                                onClick={(event) => {
                                  event.stopPropagation();
                                  openSingleImportModal(row);
                                }}
                                title="导入到多语言文件"
                                aria-label="导入到多语言文件"
                              >
                                ↗
                              </button>
                            ) : null}
                          </div>
                          {suggestion ? (
                            <div className="document-row-subline">
                              <button
                                className="ghost-suggestion-pill"
                                onClick={(event) => {
                                  event.stopPropagation();
                                  applyBatchSuggestion(row.id, suggestion.translation);
                                }}
                              >
                                写入候选
                              </button>
                            </div>
                          ) : null}
                        </div>
                      </div>
                    );
                  })
                )}
              </div>
              {!isSingleMode ? (
                <div className="document-table-footer">
                  <div
                    className={`document-table-footer-action ${
                      persistFooterDisabled ? 'disabled' : ''
                    }`}
                    role={persistFooterDisabled ? undefined : 'button'}
                    tabIndex={persistFooterDisabled ? -1 : 0}
                    aria-disabled={persistFooterDisabled}
                    onClick={handlePersistFooterAction}
                    onKeyDown={(event) => {
                      if (persistFooterDisabled) {
                        return;
                      }
                      if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        handlePersistFooterAction();
                      }
                    }}
                  >
                    <strong>写入当前文件</strong>
                    <small>{persistFooterDetail}</small>
                  </div>
                </div>
              ) : null}
            </div>
          </div>
        </section>

        <section className="panel tools-panel">
          <div className="stack-section">
            <div className="panel-head">
              <h3 className="section-title">
                AI 建议
                <InfoHint text="这里集中展示术语推荐、候选译文、对话和当前文件的批量建议。" />
              </h3>
              <div className="button-row compact-row ai-panel-actions">
                <button
                  className="secondary mini-button"
                  onClick={() => setAiChatHistoryExpanded((current) => !current)}
                  disabled={aiChatHistoryItems.length === 0}
                >
                  {aiChatHistoryExpanded ? '收起对话详情' : '展开对话详情'}
                </button>
              </div>
            </div>

            {aiChatHistoryExpanded ? (
              <div className="recommend-card ai-chat-history-card">
                <div className="panel-head compact-head">
                  <h4 className="section-title">
                    对话详情
                    <InfoHint text="按日期筛选查看每次 AI 请求的系统提示词、拼接槽位、最终请求和返回结果；候选译文也会记录在这里。" />
                  </h4>
                  <span>{filteredAiChatHistoryItems.length} 条</span>
                </div>
                {aiChatHistoryItems.length === 0 ? (
                  <p className="muted">当前还没有对话详情记录。</p>
                ) : (
                  <>
                    <div className="button-row compact-row ai-chat-history-filters">
                      <button
                        className={
                          selectedAiHistoryDay === 'all'
                            ? 'mini-button'
                            : 'secondary mini-button'
                        }
                        onClick={() => setSelectedAiHistoryDay('all')}
                      >
                        全部
                      </button>
                      {aiChatHistoryDayKeys.map((dayKey) => (
                        <button
                          key={dayKey}
                          className={
                            selectedAiHistoryDay === dayKey
                              ? 'mini-button'
                              : 'secondary mini-button'
                          }
                          onClick={() => setSelectedAiHistoryDay(dayKey)}
                        >
                          {formatHistoryDayLabel(dayKey)}
                        </button>
                      ))}
                    </div>
                    <div className="ai-chat-history-sections">
                      {groupedAiChatHistoryItems.map(([dayKey, items]) => (
                        <section key={dayKey} className="ai-chat-history-day-section">
                          <div className="ai-chat-history-day-head">
                            <strong>{formatHistoryDayLabel(dayKey)}</strong>
                            <small>{items.length} 条记录</small>
                          </div>
                          <div className="history-list compact-history-list ai-chat-history-round-list">
                            {items.map((item) => (
                              <article key={item.id} className="history-card ai-chat-history-item">
                                <div className="row-head ai-chat-history-item-head">
                                  <div>
                                    <strong>{item.aiChatDetail.title || item.title}</strong>
                                    <small className="muted">
                                      {`${formatTime(item.createdAt)} · ${item.aiChatDetail.providerLabel} · ${item.aiChatDetail.model} · ${item.aiChatDetail.promptTitle}`}
                                    </small>
                                  </div>
                                  <span className="workspace-file-chip ai-chat-history-count-chip">
                                    {`${item.aiChatDetail.selectedEntryCount} 条`}
                                  </span>
                                </div>
                                <div className="ai-chat-history-meta">
                                  <span>{`账号：${item.aiChatDetail.accountName}`}</span>
                                  <span>{`语言：${item.aiChatDetail.sourceLocale} -> ${item.aiChatDetail.targetLocale}`}</span>
                                </div>
                                <div className="ai-chat-history-blocks">
                                  <div className="ai-chat-detail-block">
                                    <span className="ai-chat-detail-label">
                                      {item.aiChatDetail.kind === 'alternatives' ? '操作' : '用户问题'}
                                    </span>
                                    <pre className="ai-chat-detail-pre">
                                      {item.aiChatDetail.question}
                                    </pre>
                                  </div>
                                  <div className="ai-chat-detail-block">
                                    <span className="ai-chat-detail-label">
                                      {item.aiChatDetail.kind === 'alternatives' ? '返回结果' : 'AI 回复'}
                                    </span>
                                    <pre className="ai-chat-detail-pre">
                                      {item.aiChatDetail.answer}
                                    </pre>
                                  </div>
                                  {item.aiChatDetail.notes ? (
                                    <div className="ai-chat-detail-block">
                                      <span className="ai-chat-detail-label">补充说明</span>
                                      <pre className="ai-chat-detail-pre">
                                        {item.aiChatDetail.notes}
                                      </pre>
                                    </div>
                                  ) : null}
                                  <div className="ai-chat-detail-block">
                                    <span className="ai-chat-detail-label">系统提示词（基础）</span>
                                    <pre className="ai-chat-detail-pre">
                                      {item.aiChatDetail.baseSystemPrompt}
                                    </pre>
                                  </div>
                                  {item.aiChatDetail.presetSystemPrompt.trim() ? (
                                    <div className="ai-chat-detail-block">
                                      <span className="ai-chat-detail-label">系统提示词（风格）</span>
                                      <pre className="ai-chat-detail-pre">
                                        {item.aiChatDetail.presetSystemPrompt}
                                      </pre>
                                    </div>
                                  ) : null}
                                  <div className="ai-chat-detail-block">
                                    <span className="ai-chat-detail-label">系统提示词（最终）</span>
                                    <pre className="ai-chat-detail-pre">
                                      {item.aiChatDetail.systemPrompt}
                                    </pre>
                                  </div>
                                  <div className="ai-chat-detail-block">
                                    <span className="ai-chat-detail-label">用户提示词（最终）</span>
                                    <pre className="ai-chat-detail-pre">
                                      {item.aiChatDetail.userPrompt}
                                    </pre>
                                  </div>
                                  <div className="ai-chat-detail-block">
                                    <span className="ai-chat-detail-label">被拼入的内容</span>
                                    <div className="ai-chat-slot-list">
                                      {item.aiChatDetail.slotValues.map((slot) => (
                                        <div key={slot.token} className="ai-chat-slot-card">
                                          <strong>{slot.label}</strong>
                                          <small>{slot.token}</small>
                                          <pre className="ai-chat-detail-pre compact">
                                            {slot.value}
                                          </pre>
                                        </div>
                                      ))}
                                      <div className="ai-chat-slot-card">
                                        <strong>已选条目</strong>
                                        <small>buildChatContext</small>
                                        <pre className="ai-chat-detail-pre compact">
                                          {item.aiChatDetail.selectedEntriesSummary}
                                        </pre>
                                      </div>
                                      <div className="ai-chat-slot-card">
                                        <strong>已选术语</strong>
                                        <small>Selected glossary terms</small>
                                        <pre className="ai-chat-detail-pre compact">
                                          {item.aiChatDetail.selectedTermsSummary}
                                        </pre>
                                      </div>
                                    </div>
                                  </div>
                                </div>
                              </article>
                            ))}
                          </div>
                        </section>
                      ))}
                    </div>
                  </>
                )}
              </div>
            ) : null}

            <div className="recommend-card">
              <div className="panel-head compact-head term-card-head">
                <h4 className="section-title">
                  推荐术语
                  <InfoHint text="展示术语库中与当前条目最相关的术语，可点击选中后参与提示词拼接。" />
                </h4>
                <div className="button-row compact-row term-card-actions">
                  <span>{selectedRecommendedTermIds.length} 已选</span>
                  <button className="secondary mini-button" onClick={selectAllRecommendedTerms}>
                    全选
                  </button>
                  <button className="secondary mini-button" onClick={clearRecommendedTerms}>
                    清空
                  </button>
                </div>
              </div>
              {recommendedTerms.length === 0 ? (
                <p className="muted">当前条目暂无术语推荐。</p>
              ) : (
                <div className="term-match-list">
                  {recommendedTerms.map((term) => (
                    <button
                      key={term.id}
                      className={`term-chip ${
                        selectedRecommendedTermIds.includes(term.id) ? 'active' : ''
                      }`}
                      onClick={() => toggleRecommendedTerm(term.id)}
                    >
                      <strong className="term-chip-source">{term.source}</strong>
                      <span className="term-chip-target">{term.target}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            <div className="recommend-card">
              <div className="panel-head compact-head">
                <h4 className="section-title">
                  当前条目候选译文
                  <InfoHint text="可以为当前条目生成多个候选译文，并一键写入译文列。" />
                </h4>
              </div>
              <div className="button-grid">
                <button
                  onClick={() => void generateCurrentAiAlternatives()}
                  disabled={isBusy || !selectedEntry || isOriginalTargetMode}
                >
                  生成 3 个候选
                </button>
                <button
                  className="secondary"
                  onClick={() => void translateCurrentRow()}
                  disabled={isBusy || !selectedEntry || isOriginalTargetMode}
                >
                  直接翻译当前条目
                </button>
              </div>
              {currentAiNotes ? <p className="muted">{currentAiNotes}</p> : null}
              <div className="candidate-list">
                {currentAiAlternatives.length === 0 ? (
                  <p className="muted">点击上方按钮后，这里会出现 3 个可直接写入的候选译文。</p>
                ) : (
                  currentAiAlternatives.map((alternative, index) => (
                    <div key={`${selectedEntry?.id}-${index}`} className="candidate-card">
                      <strong>{`候选 ${index + 1}`}</strong>
                      <p>{alternative}</p>
                      <button
                        className="secondary"
                        onClick={() => applyAlternativeTranslation(alternative)}
                      >
                        写入译文列
                      </button>
                    </div>
                  ))
                )}
              </div>
            </div>

            <div className="recommend-card">
              <div className="panel-head compact-head">
                <h4 className="section-title">
                  针对已选条目对话
                  <InfoHint text="选中一个或多个条目后，可向 AI 询问术语风险、语气一致性和翻译策略。" />
                </h4>
              </div>
              <div className="button-row compact-row chat-tone-row">
                {promptConfig.chatPresets.map((option) => (
                  <button
                    key={option.id}
                    className={selectedChatPromptId === option.id ? '' : 'secondary'}
                    onClick={() => setSelectedChatPromptId(option.id)}
                    disabled={isBusy}
                  >
                    {option.title}
                  </button>
                ))}
              </div>
              <label className="field">
                <span>自然提示</span>
                <textarea
                  rows={4}
                  value={chatInput}
                  onChange={(event) => setChatInput(event.target.value)}
                  placeholder="例如：请解释这些条目是否应该统一语气，或者指出术语风险。"
                />
              </label>
              <button
                className="secondary"
                onClick={() => void askAiAboutSelection()}
                disabled={isBusy}
              >
                向 AI 对话
              </button>

              <div className="chat-list">
                {chatMessages.length === 0 ? (
                  <p className="muted">勾选一个或多个条目后，可以在这里向 AI 询问翻译建议或术语问题。</p>
                ) : (
                  chatMessages.map((message) => (
                    <div key={message.id} className={`chat-bubble compact-chat-bubble ${message.role}`}>
                      <strong>{message.role === 'user' ? '你' : 'AI'}</strong>
                      <p>{message.content}</p>
                    </div>
                  ))
                )}
              </div>
            </div>

            <div className="recommend-card">
              <div className="panel-head compact-head">
                <h4 className="section-title">
                  一键翻译当前文件
                  <InfoHint text="针对当前文件中的未翻译条目生成建议，生成后可逐条写入或删除。" />
                </h4>
                <span>{batchSuggestions.length} 条待写入</span>
              </div>
              <div className="button-grid">
                <button
                  onClick={() => void translateCurrentDocumentSuggestions()}
                  disabled={isBusy || !activeDocumentPath || isOriginalTargetMode}
                >
                  为未翻译条目生成建议
                </button>
                <button
                  className="secondary"
                  onClick={clearAllBatchSuggestions}
                  disabled={batchSuggestions.length === 0}
                >
                  清空建议
                </button>
              </div>
              <div className="candidate-list batch-candidate-list">
                {batchSuggestions.length === 0 ? (
                  <p className="muted">批量生成后，这里会显示当前文件未翻译条目的待写入建议。</p>
                ) : (
                  batchSuggestions.map((item) => (
                    <div key={item.rowId} className="candidate-card">
                      <strong>{item.key}</strong>
                      <small>{item.filePath}</small>
                      <p>{item.translation}</p>
                      <div className="button-row compact-row">
                        <button
                          className="secondary"
                          onClick={() => applyBatchSuggestion(item.rowId, item.translation)}
                        >
                          写入
                        </button>
                        <button
                          className="ghost"
                          onClick={() => clearBatchSuggestion(item.rowId)}
                        >
                          删除
                        </button>
                      </div>
                    </div>
                  ))
                )}
              </div>
            </div>

          </div>
        </section>
      </main>
    );
  }

  function renderGlossaryPage() {
    const visibleLocales = glossaryVisibleLocales.length
      ? glossaryVisibleLocales
      : availableLanguages.map((language) => language.code);
    const tableTemplate = `88px 220px repeat(${visibleLocales.length}, 180px)`;

    return (
      <main className="single-page-layout">
        <section className="panel glossary-panel">
          <div className="panel-head">
            <h3 className="section-title">
              术语表
              <InfoHint text="支持多语言术语维护，以及表格导入导出。" />
            </h3>
            <div className="button-row compact-row">
              <button className="secondary" onClick={addGlossaryTerm}>
                新增术语
              </button>
              <button
                className="secondary"
                onClick={openGlossaryLanguageModal}
              >
                新增语言
              </button>
              <button
                className="secondary"
                onClick={() => glossaryImportInputRef.current?.click()}
              >
                表格导入
              </button>
              <button className="secondary" onClick={handleGlossaryExport}>
                表格导出
              </button>
            </div>
          </div>

          <div className="glossary-toolbar">
            <label className="field inline-search">
              <span>筛选术语</span>
              <input
                value={glossarySearch}
                onChange={(event) => setGlossarySearch(event.target.value)}
                placeholder="按 source / 任意语言术语搜索"
              />
            </label>
            <div className="language-filter-row">
              {availableLanguages.map((language) => (
                <button
                  key={language.code}
                  className={`nav-pill ${
                    visibleLocales.includes(language.code) ? 'active' : ''
                  }`}
                  onClick={() => toggleGlossaryLocale(language.code)}
                >
                  {language.code}
                </button>
              ))}
            </div>
          </div>

          <input
            ref={glossaryImportInputRef}
            className="hidden-input"
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={(event) => void handleGlossaryImport(event)}
          />

          <div className="glossary-scroll">
            <div className="glossary-table multi-lang-table">
              <div
                className="glossary-header multi-lang-row"
                style={{ gridTemplateColumns: tableTemplate }}
              >
                <span>删除</span>
                <span>原文</span>
                {visibleLocales.map((localeCode) => (
                  <span key={localeCode}>
                    {getLanguageLabel(localeCode, availableLanguages)}
                  </span>
                ))}
              </div>
              {filteredTerms.map((term) => (
                <div
                  id={`term-${term.id}`}
                  key={term.id}
                  className={`glossary-row multi-lang-row ${
                    focusedTermId === term.id ? 'active' : ''
                  }`}
                  style={{ gridTemplateColumns: tableTemplate }}
                >
                  <button
                    className="ghost mini-button glossary-delete-button"
                    onClick={() => requestRemoveGlossaryTerm(term)}
                  >
                    删除
                  </button>
                  <input
                    value={term.source}
                    onChange={(event) =>
                      updateGlossaryTerm(term.id, { source: event.target.value })
                    }
                    placeholder="术语源文案"
                  />
                  {visibleLocales.map((localeCode) => (
                    <input
                      key={`${term.id}-${localeCode}`}
                      value={resolveTermTarget(term, localeCode)}
                      onChange={(event) =>
                        updateGlossaryTerm(term.id, {
                          localeCode,
                          localizedTarget: event.target.value,
                        })
                      }
                      placeholder={localeCode}
                    />
                  ))}
                </div>
              ))}
            </div>
          </div>
        </section>
      </main>
    );
  }

  function toggleHistoryGlossaryLocale(localeCode: string) {
    setHistoryGlossaryVisibleLocales((current) => {
      if (current.includes(localeCode)) {
        const next = current.filter((code) => code !== localeCode);
        return next.length ? next : [localeCode];
      }
      return availableLanguages
        .map((language) => language.code)
        .filter((code) => current.includes(code) || code === localeCode);
    });
  }

  function renderHistoryGlossaryPage() {
    const visibleLocales = historyGlossaryVisibleLocales.length
      ? historyGlossaryVisibleLocales
      : availableLanguages.map((language) => language.code);
    const tableTemplate = `220px repeat(${visibleLocales.length}, 180px)`;

    return (
      <main className="single-page-layout">
        <section className="panel glossary-panel">
          <div className="panel-head">
            <h3 className="section-title">
              其他术语库
              <InfoHint text="这里保存已经标记为已确定的历史记录，布局与术语库一致，方便作为额外参考库查看。" />
            </h3>
            <div className="button-row compact-row">
              <button
                className="secondary"
                onClick={() =>
                  exportGlossaryWorkbook(
                    historyTerms,
                    visibleLocales,
                    availableLanguages,
                    'polylanguage-history-glossary.xlsx',
                  )
                }
              >
                表格导出
              </button>
            </div>
          </div>

          <div className="glossary-toolbar">
            <label className="field inline-search">
              <span>筛选术语</span>
              <input
                value={glossarySearch}
                onChange={(event) => setGlossarySearch(event.target.value)}
                placeholder="按 source / 任意语言术语搜索"
              />
            </label>
            <div className="language-filter-row">
              {availableLanguages.map((language) => (
                <button
                  key={`history-${language.code}`}
                  className={`nav-pill ${
                    visibleLocales.includes(language.code) ? 'active' : ''
                  }`}
                  onClick={() => toggleHistoryGlossaryLocale(language.code)}
                >
                  {language.code}
                </button>
              ))}
            </div>
          </div>

          <div className="glossary-scroll">
            <div className="glossary-table multi-lang-table">
              <div
                className="glossary-header multi-lang-row"
                style={{ gridTemplateColumns: tableTemplate }}
              >
                <span>原文</span>
                {visibleLocales.map((localeCode) => (
                  <span key={`history-header-${localeCode}`}>
                    {getLanguageLabel(localeCode, availableLanguages)}
                  </span>
                ))}
              </div>
              {historyTerms
                .filter((term) =>
                  [term.source, ...visibleLocales.map((localeCode) => resolveTermTarget(term, localeCode))]
                    .join(' ')
                    .toLowerCase()
                    .includes(glossarySearch.trim().toLowerCase()),
                )
                .map((term) => (
                  <div
                    key={`history-term-${term.id}`}
                    className="glossary-row multi-lang-row"
                    style={{ gridTemplateColumns: tableTemplate }}
                  >
                    <input value={term.source} readOnly />
                    {visibleLocales.map((localeCode) => (
                      <input
                        key={`history-${term.id}-${localeCode}`}
                        value={resolveTermTarget(term, localeCode)}
                        readOnly
                      />
                    ))}
                  </div>
                ))}
              {historyTerms.length === 0 ? (
                <div className="empty-state compact">
                  <p>当前还没有已确认历史记录。把条目标记为“已确定”后，这里会自动累计。</p>
                </div>
              ) : null}
            </div>
          </div>
        </section>
      </main>
    );
  }

  function renderSearchPage() {
    const fileResults = globalSearchResults.filter((result) => result.type === 'file');
    const entryResults = globalSearchResults.filter((result) => result.type === 'entry');
    const termResults = globalSearchResults.filter((result) => result.type === 'term');

    return (
      <main className="single-page-layout">
        <section className="panel glossary-panel">
          <div className="panel-head">
            <h3 className="section-title">
              搜索结果
              <InfoHint text="统一展示文件、字符串和术语的搜索结果，点击可直接跳转。" />
            </h3>
            <span>{submittedSearch ? `关键词：${submittedSearch}` : '请输入关键词'}</span>
          </div>

          {!submittedSearch ? (
            <div className="empty-state">
              <p>在导航栏下方输入关键词并点击搜索，就会在这里展示文件、字符串和术语结果。</p>
            </div>
          ) : globalSearchResults.length === 0 ? (
            <div className="empty-state">
              <p>没有找到匹配结果，可以尝试键名、文件名、内容或术语关键词。</p>
            </div>
          ) : (
            <div className="help-grid search-page-grid">
              <article className="help-card">
                <h4>文件</h4>
                <div className="history-list">
                  {fileResults.length === 0 ? (
                    <p className="muted">当前筛选下没有文件结果。</p>
                  ) : (
                    fileResults.map((result) => (
                      <button
                        key={result.id}
                        className="search-result"
                        onClick={() => openSearchResult(result)}
                      >
                        <strong>{result.title}</strong>
                        <span>{result.subtitle}</span>
                      </button>
                    ))
                  )}
                </div>
              </article>

              <article className="help-card">
                <h4>字符串</h4>
                <div className="history-list">
                  {entryResults.length === 0 ? (
                    <p className="muted">当前筛选下没有字符串结果。</p>
                  ) : (
                    entryResults.map((result) => (
                      <button
                        key={result.id}
                        className="search-result"
                        onClick={() => openSearchResult(result)}
                      >
                        <strong>{result.title}</strong>
                        <span>{result.subtitle}</span>
                      </button>
                    ))
                  )}
                </div>
              </article>

              <article className="help-card">
                <h4>术语</h4>
                <div className="history-list">
                  {termResults.length === 0 ? (
                    <p className="muted">当前筛选下没有术语结果。</p>
                  ) : (
                    termResults.map((result) => (
                      <button
                        key={result.id}
                        className="search-result"
                        onClick={() => openSearchResult(result)}
                      >
                        <strong>{result.title}</strong>
                        <span>{result.subtitle}</span>
                      </button>
                    ))
                  )}
                </div>
              </article>
            </div>
          )}
        </section>
      </main>
    );
  }

  function renderLanguageProgressCards(mode: 'sidebar' | 'settings') {
    return (
      <div className={`language-progress-list ${mode === 'sidebar' ? 'compact' : ''}`}>
        {languageProgressSnapshots.map((snapshot) => {
          const translationSegments = buildProgressSegments(snapshot.translationMetrics);
          const glossarySegments = buildProgressSegments(snapshot.glossaryMetrics);
          const translationHandledCount =
            snapshot.translationMetrics.normal +
            snapshot.translationMetrics.confirmed +
            snapshot.translationMetrics.pending;
          const glossaryFilledCount =
            snapshot.glossaryMetrics.total - snapshot.glossaryMetrics.empty;

          return (
            <article
              key={`${mode}-${snapshot.localeCode}`}
              className={`language-progress-card ${mode === 'sidebar' ? 'compact' : ''}`}
            >
              <div className="language-progress-head">
                <div>
                  <strong>{getLanguageLabel(snapshot.localeCode, availableLanguages)}</strong>
                  <small>{snapshot.localeCode}</small>
                </div>
                <div className="language-progress-tags">
                  {snapshot.isSource ? (
                    <span className="settings-status-badge">源语言</span>
                  ) : null}
                  {snapshot.isTarget ? (
                    <span className="settings-status-badge success">当前目标</span>
                  ) : null}
                  {!snapshot.hasTranslationFolder && !snapshot.isSource ? (
                    <span className="settings-status-badge">未导入</span>
                  ) : null}
                </div>
              </div>

              <div className="language-progress-block">
                <div className="language-progress-meta">
                  <span>翻译进度</span>
                  <strong>
                    {snapshot.translationMetrics.total
                      ? `已处理 ${translationHandledCount}/${snapshot.translationMetrics.total}`
                      : '未导入'}
                  </strong>
                </div>
                <div className="progress-track" aria-hidden="true">
                  {translationSegments.map((segment) => (
                    <div
                      key={`translation-${snapshot.localeCode}-${segment.key}`}
                      className={`progress-fill ${segment.className}`}
                      style={{ width: `${segment.percent}%` }}
                      title={`${segment.label} ${segment.count}`}
                    />
                  ))}
                </div>
                <div className="progress-legend" aria-label="翻译进度分布">
                  {translationSegments.map((segment) => (
                    <span
                      key={`translation-legend-${snapshot.localeCode}-${segment.key}`}
                      className="progress-legend-item"
                    >
                      <i className={`progress-dot ${segment.className}`} aria-hidden="true" />
                      {`${segment.label} ${segment.count}`}
                    </span>
                  ))}
                </div>
                <small>{`${getProgressPercent(
                  translationHandledCount,
                  snapshot.translationMetrics.total,
                )}%`}</small>
              </div>

              <div className="language-progress-block">
                <div className="language-progress-meta">
                  <span>术语库进度</span>
                  <strong>
                    {snapshot.glossaryMetrics.total
                      ? `已填写 ${glossaryFilledCount}/${snapshot.glossaryMetrics.total}`
                      : '暂无术语'}
                  </strong>
                </div>
                <div className="progress-track" aria-hidden="true">
                  {glossarySegments.map((segment) => (
                    <div
                      key={`glossary-${snapshot.localeCode}-${segment.key}`}
                      className={`progress-fill ${segment.className}`}
                      style={{ width: `${segment.percent}%` }}
                      title={`${segment.label} ${segment.count}`}
                    />
                  ))}
                </div>
                <div className="progress-legend" aria-label="术语库进度分布">
                  {glossarySegments.map((segment) => (
                    <span
                      key={`glossary-legend-${snapshot.localeCode}-${segment.key}`}
                      className="progress-legend-item"
                    >
                      <i className={`progress-dot ${segment.className}`} aria-hidden="true" />
                      {`${segment.label} ${segment.count}`}
                    </span>
                  ))}
                </div>
                <small>{`${getProgressPercent(
                  glossaryFilledCount,
                  snapshot.glossaryMetrics.total,
                )}%`}</small>
              </div>
            </article>
          );
        })}
      </div>
    );
  }

  function renderWorkspaceSyncTree(nodes: WorkspaceTreeNode[], depth = 0): ReactNode {
    return nodes.map((node) => (
      <div key={node.id} className="workspace-sync-tree-node">
        <div
          className={`workspace-sync-tree-item ${node.kind}`}
          style={{ paddingLeft: `${depth * 16}px` }}
        >
          <span className="tree-icon">
            {node.kind === 'folder' ? (
              <FolderShapeIcon className="tree-icon-svg" />
            ) : (
              <FileShapeIcon className="tree-icon-svg" />
            )}
          </span>
          <strong className="file-path">{node.name}</strong>
          {node.kind === 'file' ? (
            <small>{`${node.size || 0}B · ${
              node.updatedAt ? new Date(node.updatedAt).toLocaleDateString() : '-'
            }`}</small>
          ) : null}
        </div>
        {node.children.length ? (
          <div className="workspace-sync-tree-children">
            {renderWorkspaceSyncTree(node.children, depth + 1)}
          </div>
        ) : null}
      </div>
    ));
  }

  function renderHelpPage() {
    return (
      <main className="single-page-layout">
        <section className="panel help-panel">
          <div className="panel-head">
            <h3>设置与模块使用说明</h3>
          </div>

          <div className="help-grid">
            <article className="help-card">
              <h4>当前设置</h4>
              <p>{`模型：${activeAccount?.model || '未设置'}`}</p>
              <p>{`开发者：${activeProvider.label}`}</p>
              <p>{`AI 网站：${activeAccount?.baseUrl || '未设置'}`}</p>
              <p>{`密钥：${maskKey(activeAccount?.apiKey || '')}`}</p>
              <p>{`工作文件夹：${workspaceFolderName || '未连接'}`}</p>
              <p>{`源语言 / 目标语言：${workspaceState.sourceLocale} -> ${workspaceState.targetLocale}`}</p>
            </article>

            <article className="help-card">
              <h4>翻译界面</h4>
              <p>先导入源语言文件夹，再导入目标语言文件夹。系统会按“相对文件路径 + 键名”精确匹配，不使用 AI 做匹配。</p>
              <p>顶部导航负责切换“文件翻译”“字符串翻译”“术语库”等页面，底层仍共用同一套翻译数据。</p>
              <p>左侧是可直接点击跳转的语言文件树，中间是对照翻译和当前条目编辑，右侧是 AI 建议模块。</p>
              <p>导航栏下方提供统一检索，可按文件路径、键名、原文、译文搜索，点击结果会直接跳转到对应条目。</p>
              <p>支持单个条目、已选条目和整个当前文件批量翻译。</p>
            </article>

            <article className="help-card">
              <h4>术语库界面</h4>
              <p>术语库是一个可编辑的多语言表格，同一行可以同时查看和维护筛选后的语言列。</p>
              <p>支持表格导入导出；导入时会自动识别原文列、语言代码和语言名称表头。</p>
            </article>

            <article className="help-card">
              <h4>设置与导航栏</h4>
              <p>顶部栏包含品牌、页面切换、模型选择和工作区/设置快捷按钮；设置页面内部再单独提供目录侧栏。</p>
              <p>点击右上角设置按钮会进入独立的设置页面，方便集中维护 AI、文件夹和语言配置。</p>
            </article>

            <article className="help-card">
              <h4>AI 建议模块</h4>
              <p>勾选条目后，可以对单个、多个或整个当前文件发起 AI 翻译，也可以基于已选条目发起对话。</p>
              <p>对话适合讨论术语一致性、语气风格和可疑翻译，而不是做键名匹配；原文修改会先弹出提醒确认。</p>
            </article>

            <article className="help-card">
              <h4>历史记录与工作区文件</h4>
              <p>导入、导出、AI 翻译、工作区连接等操作会写入历史记录。</p>
              <p>如果已连接工作文件夹，数据会同步保存到 `.poly-language/` 目录，刷新后会自动尝试恢复。</p>
            </article>
          </div>

          <div className="panel-head help-subhead">
            <h4>当前工作区文件</h4>
          </div>
          <div className="history-list file-list">
            {workspaceFiles.length === 0 ? (
              <p className="muted">连接工作文件夹后，这里会显示 `.poly-language` 下的实际文件。</p>
            ) : (
              workspaceFiles.map((file) => (
                <div key={file.path} className="history-card file-card">
                  <div className="row-head">
                    <strong className="file-path">{file.path}</strong>
                    <span>{formatTime(file.updatedAt)}</span>
                  </div>
                  <p>{`${file.size} 字节`}</p>
                </div>
              ))
            )}
          </div>
        </section>
      </main>
    );
  }

  function renderSettingsPage() {
    const customLanguageText = workspaceState.customLanguages.length
      ? workspaceState.customLanguages.map((language) => language.label).join(' · ')
      : '暂无自定义语言。';

    const scrollToSettingsSection = (id: string) => {
      document.getElementById(id)?.scrollIntoView({
        behavior: 'smooth',
        block: 'start',
      });
    };

    const settingsDirectorySections = [
      {
        id: 'settings-ai-interface',
        label: 'AI 接口设置',
        children: AI_PROVIDERS.map((provider) => ({
          id: `settings-ai-provider-${provider.id}`,
          label: provider.label,
        })),
      },
      {
        id: 'settings-ai-prompt',
        label: 'AI 提示词设置',
        children: [
          { id: 'settings-ai-prompt-shared', label: '共享提示词' },
          { id: 'settings-ai-prompt-chat', label: '对话选项' },
          { id: 'settings-ai-prompt-slots', label: '位槽说明' },
        ],
      },
      {
        id: 'settings-folder',
        label: '文件夹设置',
        children: [
          { id: 'settings-folder-workspace', label: '工作文件夹' },
          { id: 'settings-folder-sync', label: '同步文件' },
          { id: 'settings-folder-history', label: '操作历史' },
        ],
      },
      {
        id: 'settings-language',
        label: '语言设置',
        children: [
          { id: 'settings-language-progress', label: '语言进度' },
          { id: 'settings-language-order-block', label: '显示顺序' },
          { id: 'settings-language-custom', label: '新增语言' },
        ],
      },
    ];

    const openSettingsDirectoryTarget = (
      sectionId: string,
      targetId = sectionId,
    ) => {
      setExpandedSettingsSectionId(sectionId);
      scrollToSettingsSection(targetId);
    };

    const renderCopyTargets = (sourceProviderId: AiProviderId) =>
      AI_PROVIDERS.filter((provider) => provider.id !== sourceProviderId).map((provider) => (
        <button
          key={`interface-${sourceProviderId}-${provider.id}`}
          className="secondary mini-button"
          onClick={() => copyAccountInterface(sourceProviderId, provider.id)}
        >
          {provider.label}
        </button>
      ));

    const workspaceStatusLabel =
      workspaceStatus === 'ready'
        ? '已链接'
        : workspaceStatus === 'needs-permission'
          ? '待授权'
          : '未选择';

    return (
      <main className="single-page-layout">
        <section className="panel settings-page-panel">
          <div className="panel-head">
            <h3 className="section-title">
              设置
              <InfoHint text="这里集中管理 AI 接口、提示词、工作文件夹与语言设置；右侧目录可快速跳转到对应模块。" />
            </h3>
          </div>

          <div className="settings-page-layout">
            <aside className="settings-directory">
              {settingsDirectorySections.map((section) => (
                <div key={section.id} className="settings-directory-group">
                  <button
                    className={`secondary settings-directory-link ${
                      expandedSettingsSectionId === section.id ? 'active' : ''
                    }`}
                    onClick={() => openSettingsDirectoryTarget(section.id)}
                  >
                    {section.label}
                  </button>
                  {expandedSettingsSectionId === section.id && section.children.length ? (
                    <div className="settings-directory-sublist">
                      {section.children.map((child) => (
                        <button
                          key={child.id}
                          className="settings-directory-sublink"
                          onClick={() => openSettingsDirectoryTarget(section.id, child.id)}
                        >
                          {child.label}
                        </button>
                      ))}
                    </div>
                  ) : null}
                </div>
              ))}
            </aside>

            <div className="settings-page-sections">
              <section id="settings-ai-interface" className="recommend-card settings-section">
                <div className="panel-head compact-head">
                  <h4 className="section-title">
                    AI 接口设置
                    <InfoHint text="按开发者分组维护模型、接口地址和 API Key；每组都可以单独测试，并可复制到其他组。" />
                  </h4>
                </div>

                <div className="settings-provider-list">
                  {AI_PROVIDERS.map((provider) => {
                    const account =
                      accounts.find((item) => item.providerId === provider.id) ||
                      createDefaultAccount(provider.id);
                    const status = aiConnectionChecks[provider.id] || {
                      status: 'idle',
                      message: '尚未测试连接。',
                    };

                    return (
                      <article
                        key={provider.id}
                        id={`settings-ai-provider-${provider.id}`}
                        className="settings-provider-card settings-subsection"
                      >
                        <div className="panel-head compact-head">
                          <div>
                            <h5 className="section-title settings-provider-title">
                              {provider.label}
                            </h5>
                            <div className="settings-provider-meta">
                              <span className="settings-status-badge">
                                {account.model}
                              </span>
                              {activeAccount?.providerId === provider.id ? (
                                <span className="settings-status-badge success">当前使用中</span>
                              ) : null}
                            </div>
                          </div>
                          <div className="button-row compact-row settings-inline-actions">
                            <span className={`settings-status-badge ${status.status}`}>
                              {status.status === 'testing'
                                ? '测试中'
                                : status.status === 'success'
                                  ? '已连接'
                                  : status.status === 'error'
                                    ? '失败'
                                    : '未测试'}
                            </span>
                            <button
                              className="secondary mini-button"
                              onClick={() => setActiveProviderAccount(provider.id)}
                            >
                              设为当前
                            </button>
                            <button
                              className="secondary mini-button"
                              onClick={() => void testAiConnection(provider.id)}
                            >
                              测试连接
                            </button>
                          </div>
                        </div>

                        <div className="settings-form-grid ai-settings-grid">
                          <label className="field">
                            <span>模型</span>
                            <select
                              value={account.model}
                              onChange={(event) => {
                                updateAccount(provider.id, { model: event.target.value });
                                setActiveProviderAccount(provider.id);
                              }}
                            >
                              {MODEL_OPTIONS.filter(
                                (option) => option.providerId === provider.id,
                              ).map((option) => (
                                <option key={option.value} value={option.value}>
                                  {option.value}
                                </option>
                              ))}
                            </select>
                          </label>
                          <label className="field">
                            <span>接口地址</span>
                            <input
                              value={account.baseUrl}
                              onChange={(event) =>
                                updateAccount(provider.id, { baseUrl: event.target.value })
                              }
                              placeholder={provider.defaultBaseUrl}
                            />
                          </label>
                        </div>

                        <div className="settings-provider-info">
                          <span className="workspace-file-chip">{provider.requestMethod}</span>
                          <a
                            className="link-button"
                            href={provider.docUrl}
                            target="_blank"
                            rel="noreferrer"
                          >
                            文档链接
                          </a>
                          {provider.nativeEndpoint ? (
                            <span className="workspace-file-chip">{provider.nativeEndpoint}</span>
                          ) : null}
                        </div>

                        <label className="field">
                          <span>API Key</span>
                          <input
                            value={account.apiKey}
                            onChange={(event) =>
                              updateAccount(provider.id, { apiKey: event.target.value })
                            }
                            placeholder="sk-..."
                          />
                        </label>

                        <div className="settings-copy-row">
                          <span className="muted">复制接口到其他组</span>
                          <div className="button-row compact-row">
                            {renderCopyTargets(provider.id)}
                          </div>
                        </div>
                        <p className="muted settings-status-text">{status.message}</p>
                      </article>
                    );
                  })}
                </div>
              </section>

              <section id="settings-ai-prompt" className="recommend-card settings-section">
                <div className="panel-head compact-head">
                  <h4 className="section-title">
                    AI 提示词设置
                    <InfoHint text="无论当前模型和运营商是什么，这里都只维护一套共享提示词；支持新增自定义对话选项，并通过位槽自动拼接术语、语言和历史记录。" />
                  </h4>
                </div>

                <article
                  id="settings-ai-prompt-shared"
                  className="settings-provider-card prompt-shared-card settings-subsection"
                >
                  <div className="panel-head compact-head">
                    <div>
                      <h5 className="section-title settings-provider-title">共享提示词</h5>
                      <p className="muted">
                        当前模型、运营商、接口组都会共用这一套提示词配置。
                      </p>
                    </div>
                    <button className="secondary mini-button" onClick={addCustomPromptPreset}>
                      新增自定义配置
                    </button>
                  </div>

                  <div className="shared-prompt-grid">
                    <article className="prompt-config-card">
                      <div className="panel-head compact-head">
                        <div className="prompt-config-meta">
                          <strong>翻译默认提示词</strong>
                          <small>用于单条、批量和候选生成</small>
                        </div>
                        <button
                          className="secondary mini-button"
                          onClick={() => openPromptEditor({ type: 'translation' })}
                        >
                          编辑
                        </button>
                      </div>
                      <p className="muted">{getPromptPreview(promptConfig.translationPrompt)}</p>
                      <div className="prompt-assembly-note">
                        <strong>当前固定拼接位置</strong>
                        <small>
                          要翻译的原文目前默认拼在翻译请求正文 `userPrompt` 的
                          `Source text: ...` 这一行；如果你在共享提示词里再插入
                          {' `{{SOURCE_TEXT}}` '}，就会额外再带一份进入 `systemPrompt`。
                        </small>
                      </div>
                    </article>

                    <article className="prompt-config-card">
                      <div className="panel-head compact-head">
                        <div className="prompt-config-meta">
                          <strong>对话默认提示词</strong>
                          <small>所有“针对已选条目对话”先拼这条</small>
                        </div>
                        <button
                          className="secondary mini-button"
                          onClick={() => openPromptEditor({ type: 'chat-base' })}
                        >
                          编辑
                        </button>
                      </div>
                      <p className="muted">{getPromptPreview(promptConfig.chatBasePrompt)}</p>
                    </article>
                  </div>

                  <div
                    id="settings-ai-prompt-chat"
                    className="settings-folder-files prompt-config-list settings-subsection"
                  >
                    <div className="panel-head compact-head">
                      <h5 className="section-title">对话选项</h5>
                      <span className="muted">
                        当前使用：{selectedChatPrompt.title}
                      </span>
                    </div>
                    <div className="settings-prompt-list">
                      {promptConfig.chatPresets.map((preset) => (
                        <article
                          key={preset.id}
                          className={`prompt-config-card ${
                            selectedChatPromptId === preset.id ? 'active' : ''
                          }`}
                        >
                          <div className="panel-head compact-head">
                            <div className="prompt-config-meta">
                              <strong>{preset.title}</strong>
                              <small>{preset.builtIn ? '内置选项' : '自定义选项'}</small>
                            </div>
                            <div className="button-row compact-row">
                              <button
                                className={selectedChatPromptId === preset.id ? '' : 'secondary'}
                                onClick={() => setSelectedChatPromptId(preset.id)}
                              >
                                用于对话
                              </button>
                              <button
                                className="secondary mini-button"
                                onClick={() =>
                                  openPromptEditor({
                                    type: 'preset',
                                    presetId: preset.id,
                                  })
                                }
                              >
                                编辑
                              </button>
                              {!preset.builtIn ? (
                                <button
                                  className="ghost mini-button"
                                  onClick={() => removeCustomPromptPreset(preset.id)}
                                >
                                  删除
                                </button>
                              ) : null}
                            </div>
                          </div>
                          <p className="muted">{getPromptPreview(preset.prompt)}</p>
                        </article>
                      ))}
                    </div>
                  </div>

                  <div
                    id="settings-ai-prompt-slots"
                    className="prompt-slot-legend settings-subsection"
                  >
                    {PROMPT_SLOT_DEFINITIONS.map((slot) => (
                      <div key={slot.id} className={`prompt-slot-card ${slot.accentClass}`}>
                        <strong>{slot.label}</strong>
                        <code>{slot.token}</code>
                        <small>{slot.description}</small>
                      </div>
                    ))}
                  </div>
                </article>
              </section>

              <section id="settings-folder" className="recommend-card settings-section">
                <div className="panel-head compact-head">
                  <h4 className="section-title">
                    文件夹设置
                    <InfoHint text="管理当前连接的工作文件夹；连接后，历史记录、同步文件和导出内容都会写入该目录。" />
                  </h4>
                </div>

                <div
                  id="settings-folder-workspace"
                  className={`settings-folder-action-card ${
                    workspaceStatus === 'ready' ? 'ready' : ''
                  } settings-subsection`}
                >
                  <div className="settings-folder-header-row">
                    <div>
                      <strong>工作文件夹</strong>
                      <small>负责保存本地工作区状态与同步文件</small>
                    </div>
                    <div className="settings-folder-actions-inline">
                      <span
                        className={`settings-status-badge ${
                          workspaceStatus === 'ready'
                            ? 'success'
                            : workspaceStatus === 'needs-permission'
                              ? 'testing'
                              : ''
                        }`}
                      >
                        {workspaceStatusLabel}
                      </span>
                      <button
                        className="settings-folder-select-button"
                        onClick={() => void chooseWorkspaceFolder()}
                        disabled={!directoryPickerSupported}
                      >
                        选择文件夹
                      </button>
                      {workspaceStatus === 'needs-permission' ? (
                        <button
                          className="secondary settings-folder-slim-button"
                          onClick={() => void reconnectWorkspaceFolder()}
                        >
                          重新授权
                        </button>
                      ) : null}
                      {workspaceHandle ? (
                        <button
                          className="ghost settings-folder-slim-button"
                          onClick={() => void disconnectWorkspaceFolder()}
                        >
                          断开连接
                        </button>
                      ) : null}
                    </div>
                  </div>
                  <div className="settings-folder-path-row">
                    <span className="settings-folder-path-chip">
                      {workspaceFolderName || '未选择工作文件夹'}
                    </span>
                    <span className="settings-folder-path-chip">
                      {`源：${workspaceState.sourceFolderName || '未导入'}`}
                    </span>
                    <span className="settings-folder-path-chip">
                      {`目标：${workspaceState.targetFolderName || '未导入'}`}
                    </span>
                  </div>
                  <p className="muted settings-folder-caption">
                    这里选择的是整个本地工作目录，不是某一个语言文件夹。
                  </p>
                </div>

                <div className="settings-folder-secondary settings-folder-secondary-tight">
                  <button
                    className="secondary"
                    onClick={() => {
                      if (!requireWorkspace('保存设置')) {
                        return;
                      }
                      void persistWorkspace('设置已保存到工作区。');
                    }}
                  >
                    保存设置
                  </button>
                  <p className="muted">
                    会把当前工作区状态、历史记录、术语库和 AI 账户写回 `.poly-language/`
                    目录。
                  </p>
                </div>

                <div
                  id="settings-folder-sync"
                  className="settings-folder-files settings-subsection"
                >
                  <div className="panel-head compact-head">
                    <h5 className="section-title">工作区同步文件</h5>
                  </div>
                  <p className="muted">
                    这里显示 `.poly-language/` 的同步树，横向按分组排开，可左右滚动查看。
                  </p>
                </div>

                <div className="workspace-sync-groups settings-file-list workspace-sync-strip">
                  {workspaceSyncGroups.length === 0 ? (
                    <p className="muted">
                      连接工作文件夹后，这里会显示 `.poly-language` 下的实际文件。
                    </p>
                  ) : (
                    workspaceSyncGroups.map((group) => (
                      <section key={group.id} className="workspace-sync-group-card">
                        <div className="panel-head compact-head">
                          <h5 className="section-title">
                            {group.localeCode ? `${group.localeCode} · ${group.label}` : '工作区'}
                            {group.localeCode ? (
                              <span className="settings-status-badge">{group.localeCode}</span>
                            ) : null}
                          </h5>
                        </div>
                        <div className="workspace-sync-tree">
                          {group.nodes.length ? (
                            renderWorkspaceSyncTree(group.nodes)
                          ) : (
                            <p className="muted">当前分组还没有同步文件。</p>
                          )}
                        </div>
                      </section>
                    ))
                  )}
                </div>

                <div
                  id="settings-folder-history"
                  className="settings-folder-files folder-history-block settings-subsection"
                >
                  <div className="panel-head compact-head">
                    <h5 className="section-title">文件夹历史操作</h5>
                  </div>
                  <p className="muted">
                    这里记录文件夹相关的导入、导出历史；带快照的记录支持回滚。
                  </p>
                </div>

                <div className="folder-history-list">
                  {folderOperationHistory.length === 0 ? (
                    <p className="muted">当前还没有文件夹相关历史。</p>
                  ) : (
                    folderOperationHistory.map((item) => (
                      <article key={`folder-history-${item.id}`} className="history-card folder-history-card">
                        <div className="panel-head compact-head">
                          <div>
                            <strong>{item.title}</strong>
                            <small className="muted">{formatTime(item.createdAt)}</small>
                          </div>
                          <button
                            className="secondary mini-button"
                            onClick={() => setPendingFolderHistoryRollback(item)}
                            disabled={!item.folderSnapshot?.entries?.length}
                          >
                            回滚
                          </button>
                        </div>
                        <p>{item.detail}</p>
                      </article>
                    ))
                  )}
                </div>
              </section>

              <section id="settings-language" className="recommend-card settings-section">
                <div className="panel-head compact-head">
                  <h4 className="section-title">
                    语言设置
                    <InfoHint text="这里可以查看当前可用语言，以及每种语言的翻译进度和术语覆盖率，并补充新的自定义语言选项。" />
                  </h4>
                </div>

                <div className="settings-language-summary">
                  <span className="workspace-file-chip">
                    {`源语言：${getLanguageLabel(workspaceState.sourceLocale, availableLanguages)}`}
                  </span>
                  <span className="workspace-file-chip">
                    {`目标语言：${getLanguageLabel(workspaceState.targetLocale, availableLanguages)}`}
                  </span>
                </div>

                <div id="settings-language-progress" className="settings-subsection">
                  {renderLanguageProgressCards('settings')}
                </div>

                <div
                  id="settings-language-order-block"
                  className="settings-language-order settings-subsection"
                >
                  <div className="panel-head compact-head">
                    <h5 className="section-title">
                      语言显示顺序
                      <InfoHint text="这里调整的顺序会同步到语言设置展示顺序，并作为术语库语言列的默认顺序。" />
                    </h5>
                  </div>
                  <div className="settings-language-order-list">
                    {availableLanguages.map((language, index) => (
                      <div key={`language-order-${language.code}`} className="settings-language-order-item">
                        <div className="settings-language-order-meta">
                          <div>
                            <strong>{`${language.label} · ${language.code}`}</strong>
                          </div>
                          <div className="language-progress-tags">
                            {language.code === workspaceState.sourceLocale ? (
                              <span className="settings-status-badge">源语言</span>
                            ) : null}
                            {language.code === workspaceState.targetLocale ? (
                              <span className="settings-status-badge success">当前目标</span>
                            ) : null}
                          </div>
                        </div>
                        <div className="button-row compact-row settings-language-order-buttons">
                          <button
                            className="secondary mini-button"
                            onClick={() => moveLanguageDisplayOrder(language.code, 'up')}
                            disabled={index === 0}
                          >
                            上移
                          </button>
                          <button
                            className="secondary mini-button"
                            onClick={() => moveLanguageDisplayOrder(language.code, 'down')}
                            disabled={index === availableLanguages.length - 1}
                          >
                            下移
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                <div id="settings-language-custom" className="settings-subsection">
                  <div className="locale-grid">
                    <label className="field">
                      <span>语言代码</span>
                      <input
                        value={languageDraft.code}
                        onChange={(event) =>
                          setLanguageDraft((current) => ({
                            ...current,
                            code: event.target.value,
                          }))
                        }
                        placeholder="fr"
                      />
                    </label>
                    <label className="field">
                      <span>语言名称</span>
                      <input
                        value={languageDraft.label}
                        onChange={(event) =>
                          setLanguageDraft((current) => ({
                            ...current,
                            label: event.target.value,
                          }))
                        }
                        placeholder="法语 (fr)"
                      />
                    </label>
                  </div>

                  <div className="settings-actions inline-settings-actions">
                    <button className="secondary" onClick={() => void addCustomLanguage()}>
                      新增语言
                    </button>
                    <span className="muted">{customLanguageText}</span>
                  </div>
                </div>
              </section>
            </div>
          </div>
        </section>
      </main>
    );
  }

  return (
    <div className="app-shell">
      <header className="topbar narrow-topbar">
        <div className="brand-block">
          <div className="diamond-mark">
            <PolyLanguageIcon />
          </div>
          <div>
            <p className="eyebrow">localization workspace</p>
            <h1>POLYLANGUAGE</h1>
          </div>
        </div>

        <div className="topbar-tabs">
          {PAGE_LABELS.map((item) => (
            <button
              key={item.id}
              className={`nav-pill ${page === item.id ? 'active' : ''}`}
              onClick={() => setPage(item.id)}
            >
              {item.label}
            </button>
          ))}
        </div>

        <div className="toolbar compact-toolbar topbar-tools">
          <label className="field compact-field model-field model-compact">
            <select
              value={activeAccount?.model || MODEL_OPTIONS[0].value}
              onChange={(event) => handleModelSelection(event.target.value)}
            >
              {MODEL_OPTIONS.map((option) => (
                <option key={option.value} value={option.value}>
                  {option.value}
                </option>
              ))}
            </select>
          </label>
          <button
            className="secondary mini-button icon-button"
            onClick={() =>
              workspaceHandle || workspaceStatus === 'needs-permission'
                ? openWorkspacePanel()
                : openWorkspacePanel({
                    title: '需要先选择历史文件夹',
                    message: '当前还没有选择历史文件夹。',
                    detail: '选择后即可启用本地历史记录、工作区同步和导出快照。',
                  })
            }
            title="历史文件夹"
            aria-label="历史文件夹"
            disabled={!directoryPickerSupported}
          >
            <FolderShapeIcon className="button-icon-svg" />
          </button>
          <button
            className={`secondary mini-button icon-button ${page === 'settings' ? 'topbar-icon-active' : ''}`}
            onClick={() => setPage('settings')}
            title="设置"
            aria-label="设置"
          >
            <span aria-hidden="true">⋯</span>
          </button>
        </div>
      </header>

      <section className="search-strip">
        <div className="search-strip-main search-strip-form">
          <label className="field search-input-field">
            <span className="search-leading-icon" aria-hidden="true">
              ⌕
            </span>
            <input
              value={globalSearch}
              onChange={(event) => setGlobalSearch(event.target.value)}
              onKeyDown={(event) => {
                if (event.key === 'Enter') {
                  executeGlobalSearch();
                }
              }}
              placeholder="检索键名、内容、文件名、术语"
            />
          </label>
          <div className="search-mode-tabs search-toolbar-group">
            <button
              className={`nav-pill ${searchMode === 'all' ? 'active' : ''}`}
              onClick={() => setSearchMode('all')}
            >
              全部
            </button>
            <button
              className={`nav-pill ${searchMode === 'file' ? 'active' : ''}`}
              onClick={() => setSearchMode('file')}
            >
              文件
            </button>
            <button
              className={`nav-pill ${searchMode === 'string' ? 'active' : ''}`}
              onClick={() => setSearchMode('string')}
            >
              字符串
            </button>
            <button
              className={`nav-pill ${searchMode === 'term' ? 'active' : ''}`}
              onClick={() => setSearchMode('term')}
            >
              术语
            </button>
          </div>
          <label
            className={`field compact-field search-status-field inline-select status-tone-${getSearchStatusTone(
              searchStatusFilter,
            )}`}
          >
            <span>状态</span>
            <select
              value={searchStatusFilter}
              onChange={(event) =>
                setSearchStatusFilter(event.target.value as SearchStatusFilter)
              }
            >
              {SEARCH_STATUS_OPTIONS.map((option) => (
                <option key={option.value} value={option.value}>
                  {option.label}
                </option>
              ))}
            </select>
          </label>
          <div className="search-action-wrap">
            <button onClick={executeGlobalSearch}>搜索</button>
          </div>
          <div className="search-strip-meta">
            <span>{submittedSearch ? `最近搜索：${submittedSearch}` : '尚未执行搜索'}</span>
            <span>{`结果数 ${globalSearchResults.length}`}</span>
          </div>
        </div>
      </section>

      {page === 'documentTranslation' ? renderTranslationPage('document') : null}
      {page === 'singleTranslation' ? renderTranslationPage('single') : null}
      {page === 'glossary' ? renderGlossaryPage() : null}
      {page === 'historyGlossary' ? renderHistoryGlossaryPage() : null}
      {page === 'search' ? renderSearchPage() : null}
      {page === 'help' ? renderHelpPage() : null}
      {page === 'settings' ? renderSettingsPage() : null}

      {glossaryLanguageModalOpen ? (
        <div className="settings-overlay" onClick={closeGlossaryLanguageModal}>
          <aside
            className="settings-panel confirm-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>新增语言</h3>
              <button className="ghost" onClick={closeGlossaryLanguageModal}>
                关闭
              </button>
            </div>

            <label className="field">
              <span>语言代码</span>
              <input
                value={languageDraft.code}
                onChange={(event) =>
                  setLanguageDraft((current) => ({
                    ...current,
                    code: event.target.value,
                  }))
                }
                placeholder="fr"
              />
            </label>

            <label className="field">
              <span>语言名称</span>
              <input
                value={languageDraft.label}
                onChange={(event) =>
                  setLanguageDraft((current) => ({
                    ...current,
                    label: event.target.value,
                  }))
                }
                placeholder="法语 (fr)"
              />
            </label>

            <p className="muted">
              新增后会同步到语言设置，并在已连接工作区时自动创建对应语言文件夹。
            </p>

            <div className="settings-actions">
              <button className="secondary" onClick={closeGlossaryLanguageModal}>
                取消
              </button>
              <button onClick={() => void addCustomLanguage(true)}>确认新增</button>
            </div>
          </aside>
        </div>
      ) : null}

      {uploadModalOpen ? (
        <div className="settings-overlay" onClick={() => setUploadModalOpen(false)}>
          <aside
            className="settings-panel upload-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>{uploadKind === 'folder' ? '上传文件夹' : '上传文件'}</h3>
              <button className="ghost" onClick={() => setUploadModalOpen(false)}>
                关闭
              </button>
            </div>

            <label className="field">
              <span>上传到语言文件夹</span>
              <select
                value={uploadLocale}
                onChange={(event) => setUploadLocale(event.target.value)}
              >
                {uploadLocaleOptions.map((localeCode) => (
                  <option key={localeCode} value={localeCode}>
                    {getLanguageLabel(localeCode, availableLanguages)}
                  </option>
                ))}
              </select>
            </label>

            <div className="button-row compact-row upload-picker-row">
              <button
                className="secondary"
                onClick={() =>
                  uploadKind === 'folder'
                    ? uploadFolderInputRef.current?.click()
                    : uploadFileInputRef.current?.click()
                }
              >
                {uploadKind === 'folder' ? '选择文件夹' : '选择文件'}
              </button>
              {uploadDrafts.length ? (
                <span className="muted">{`已选择 ${uploadDrafts.length} 个文件`}</span>
              ) : (
                <span className="muted">
                  {`默认保留上次选择的语言目录：${uploadLocale}`}
                </span>
              )}
            </div>

            <div className="candidate-list upload-draft-list">
              {uploadDrafts.length === 0 ? (
                <p className="muted">请选择 JSON 文件或文件夹，系统会自动写入对应语言目录。</p>
              ) : (
                uploadDrafts.map((draft) => (
                  <div key={draft.id} className="candidate-card">
                    <strong>{draft.relativePath}</strong>
                    <small>{draft.file.name}</small>
                    {uploadConflicts.some((item) => item.id === draft.id) ? (
                      <div className="upload-conflict-card">
                        {uploadConflicts
                          .filter((item) => item.id === draft.id)
                          .map((item) => (
                            <div key={item.id} className="field">
                              <span>重名处理</span>
                              <div className="button-row compact-row">
                                <button
                                  className={item.action === 'overwrite' ? '' : 'secondary'}
                                  onClick={() =>
                                    updateUploadConflict(item.id, { action: 'overwrite' })
                                  }
                                >
                                  覆盖
                                </button>
                                <button
                                  className={item.action === 'coexist' ? '' : 'secondary'}
                                  onClick={() =>
                                    updateUploadConflict(item.id, { action: 'coexist' })
                                  }
                                >
                                  共存
                                </button>
                              </div>
                              {item.action === 'coexist' ? (
                                <input
                                  value={item.nextPath}
                                  onChange={(event) =>
                                    updateUploadConflict(item.id, {
                                      nextPath: event.target.value,
                                    })
                                  }
                                />
                              ) : null}
                            </div>
                          ))}
                      </div>
                    ) : null}
                  </div>
                ))
              )}
            </div>

            <div className="settings-actions">
              <button className="secondary" onClick={() => setUploadModalOpen(false)}>
                取消
              </button>
              <button onClick={() => void submitUploadDrafts()}>开始上传</button>
            </div>
          </aside>
        </div>
      ) : null}

      {fileMappingModalOpen ? (
        <div className="settings-overlay" onClick={() => setFileMappingModalOpen(false)}>
          <aside
            className="settings-panel upload-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>选择对应英文文件</h3>
              <button className="ghost" onClick={() => setFileMappingModalOpen(false)}>
                关闭
              </button>
            </div>

            <p className="muted">
              检测到目标语言目录中存在英文目录里没有的文件，请为这些文件选择对应的英文来源。
            </p>

            <div className="candidate-list upload-draft-list">
              {pendingFileMappings.map((item, index) => (
                <div key={`${item.targetLocale}:${item.targetPath}`} className="candidate-card">
                  <strong>{item.targetPath}</strong>
                  <small>{item.targetLocale}</small>
                  <label className="field">
                    <span>对应英文文件</span>
                    <select
                      value={item.selectedSourcePath}
                      onChange={(event) =>
                        setPendingFileMappings((current) =>
                          current.map((mapping, mappingIndex) =>
                            mappingIndex === index
                              ? { ...mapping, selectedSourcePath: event.target.value }
                              : mapping,
                          ),
                        )
                      }
                    >
                      {item.sourceOptions.map((sourcePath) => (
                        <option key={sourcePath} value={sourcePath}>
                          {sourcePath}
                        </option>
                      ))}
                    </select>
                  </label>
                </div>
              ))}
            </div>

            <div className="settings-actions">
              <button className="secondary" onClick={() => setFileMappingModalOpen(false)}>
                稍后处理
              </button>
              <button onClick={() => void applyPendingFileMappings()}>确认对应关系</button>
            </div>
          </aside>
        </div>
      ) : null}

      {workspacePanelOpen ? (
        <div
          className="settings-overlay"
          onClick={() => {
            setWorkspacePanelOpen(false);
            setWorkspacePrompt(null);
          }}
        >
          <aside className="settings-panel workspace-panel" onClick={(event) => event.stopPropagation()}>
            <div className="panel-head">
              <h3>{workspacePrompt?.title || '工作文件夹'}</h3>
              <button
                className="ghost"
                onClick={() => {
                  setWorkspacePanelOpen(false);
                  setWorkspacePrompt(null);
                }}
              >
                关闭
              </button>
            </div>

            <div className="workspace-banner workspace-banner-inline">
              <span className="workspace-file-chip">
                {workspaceFolderName || '未连接'}
              </span>
              <InfoHint
                text={
                  workspacePrompt?.detail ||
                  '后续导出和历史记录都会写入这个目录。'
                }
              />
            </div>

            <div className="summary-bar settings-summary">
              <div className="summary-chip">
                <span>文件夹</span>
                <strong>{workspaceFolderName || '未连接'}</strong>
              </div>
              <div className="summary-chip">
                <span>状态</span>
                <strong>
                  {workspaceStatus === 'ready'
                    ? '已连接'
                    : workspaceStatus === 'needs-permission'
                      ? '待授权'
                      : '未选择'}
                </strong>
              </div>
              <div className="summary-chip">
                <span>原文文件夹</span>
                <strong>{workspaceState.sourceFolderName || '未导入'}</strong>
              </div>
              <div className="summary-chip">
                <span>译文文件夹</span>
                <strong>{workspaceState.targetFolderName || '未导入'}</strong>
              </div>
            </div>

            <div className="settings-actions">
              <button onClick={() => void chooseWorkspaceFolder()} disabled={!directoryPickerSupported}>
                选择文件夹
              </button>
              {workspaceStatus === 'needs-permission' ? (
                <button className="secondary" onClick={() => void reconnectWorkspaceFolder()}>
                  重新授权
                </button>
              ) : null}
              {workspaceHandle ? (
                <button className="ghost" onClick={() => void disconnectWorkspaceFolder()}>
                  断开连接
                </button>
              ) : null}
            </div>

            <div className="panel-head help-subhead">
              <h4>最近同步文件</h4>
            </div>
            <div className="history-list file-list workspace-file-list">
              {workspaceFiles.length === 0 ? (
                <p className="muted">选择工作文件夹后，这里会显示 `.poly-language` 目录下的同步文件。</p>
              ) : (
                workspaceFiles.slice(0, 12).map((file) => (
                  <div key={file.path} className="history-card file-card">
                    <div className="row-head">
                      <strong className="file-path">{file.path}</strong>
                      <span>{formatTime(file.updatedAt)}</span>
                    </div>
                    <p>{`${file.size} 字节`}</p>
                  </div>
                ))
              )}
            </div>
          </aside>
        </div>
      ) : null}

      {promptEditorModal ? (
        <div className="settings-overlay" onClick={closePromptEditor}>
          <aside
            className="settings-panel confirm-panel prompt-editor-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>{promptEditorModal.heading}</h3>
              <button className="ghost" onClick={closePromptEditor}>
                关闭
              </button>
            </div>

            <p className="muted">{promptEditorModal.description}</p>

            {promptEditorModal.allowCustomTitle ? (
              <label className="field">
                <span>标题（最多 5 个字）</span>
                <input
                  value={promptEditorModal.titleValue}
                  onChange={(event) =>
                    updatePromptEditorDraft({ titleValue: event.target.value })
                  }
                  placeholder="例如：更稳重"
                />
              </label>
            ) : null}

            <div className="prompt-slot-toolbar">
              <span className="muted">点击位槽按钮，在光标处插入：</span>
              <div className="button-row compact-row prompt-slot-buttons">
                {PROMPT_SLOT_DEFINITIONS.map((slot) => (
                  <button
                    key={`slot-${slot.id}`}
                    className={`secondary mini-button prompt-slot-button ${slot.accentClass}`}
                    onClick={() => insertPromptSlotToken(slot.token)}
                    title={slot.description}
                  >
                    {slot.label}
                  </button>
                ))}
              </div>
            </div>

            <label className="field">
              <span>提示词内容</span>
              <textarea
                ref={promptEditorTextareaRef}
                rows={12}
                value={promptEditorModal.promptValue}
                onChange={(event) =>
                  updatePromptEditorDraft({ promptValue: event.target.value })
                }
                onClick={rememberPromptEditorSelection}
                onKeyUp={rememberPromptEditorSelection}
                onSelect={rememberPromptEditorSelection}
                placeholder="在这里编辑提示词；也可以点击上面的位槽按钮插入动态内容。"
              />
            </label>

            <div className="prompt-preview-block">
              <span className="muted">位槽高亮预览</span>
              <div className="prompt-preview-surface">
                {renderPromptTemplatePreview(promptEditorModal.promptValue)}
              </div>
            </div>

            <div className="prompt-slot-legend compact">
              {PROMPT_SLOT_DEFINITIONS.map((slot) => (
                <div key={`slot-help-${slot.id}`} className={`prompt-slot-card ${slot.accentClass}`}>
                  <strong>{slot.label}</strong>
                  <code>{slot.token}</code>
                  <small>{slot.description}</small>
                </div>
              ))}
            </div>

            <div className="settings-actions">
              <button className="secondary" onClick={closePromptEditor}>
                取消
              </button>
              <button onClick={commitPromptEditor}>保存提示词</button>
            </div>
          </aside>
        </div>
      ) : null}

      {singleImportModal ? (
        <div className="settings-overlay" onClick={() => setSingleImportModal(null)}>
          <aside className="settings-panel confirm-panel" onClick={(event) => event.stopPropagation()}>
            <div className="panel-head">
              <h3>导入到多语言文件</h3>
            </div>

            <label className="field">
              <span>目标文件</span>
              <select
                value={singleImportModal.targetFilePath}
                onChange={(event) =>
                  setSingleImportModal((current) =>
                    current
                      ? {
                          ...current,
                          targetFilePath: event.target.value,
                          conflict: false,
                        }
                      : current,
                  )
                }
              >
                {workspaceDocuments.map((document) => (
                  <option key={document.filePath} value={document.filePath}>
                    {document.filePath}
                  </option>
                ))}
              </select>
            </label>

            {singleImportModal.conflict ? (
              <p className="muted danger-text">
                这个 key 在目标文件中已经存在。你可以选择覆盖，或者放弃这次导入。
              </p>
            ) : (
              <p className="muted">确认后会把当前字符串翻译的原文和译文写入对应的多语言文件。</p>
            )}

            <div className="settings-actions">
              <button className="secondary" onClick={() => setSingleImportModal(null)}>
                放弃
              </button>
              <button onClick={() => submitSingleImport(singleImportModal.conflict)}>
                {singleImportModal.conflict ? '覆盖导入' : '确认导入'}
              </button>
            </div>
          </aside>
        </div>
      ) : null}

      {pendingFolderHistoryRollback ? (
        <div
          className="settings-overlay"
          onClick={() => setPendingFolderHistoryRollback(null)}
        >
          <aside
            className="settings-panel confirm-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>回滚文件夹操作</h3>
            </div>

            <p className="muted">
              这会把该次导入或导出涉及的文件恢复到操作前状态。
            </p>

            <label className="field">
              <span>历史记录</span>
              <textarea rows={3} value={pendingFolderHistoryRollback.detail} readOnly />
            </label>
            <label className="field">
              <span>时间</span>
              <input value={formatTime(pendingFolderHistoryRollback.createdAt)} readOnly />
            </label>

            <div className="settings-actions">
              <button
                className="secondary"
                onClick={() => setPendingFolderHistoryRollback(null)}
              >
                取消
              </button>
              <button onClick={() => void rollbackFolderHistoryItem()}>确认回滚</button>
            </div>
          </aside>
        </div>
      ) : null}

      {pendingGlossaryDelete ? (
        <div className="settings-overlay" onClick={() => setPendingGlossaryDelete(null)}>
          <aside
            className="settings-panel confirm-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>删除术语</h3>
            </div>

            <p className="muted">
              删除后这条术语会立即从术语库移除，相关语言列内容也会一起删除。
            </p>

            <label className="field">
              <span>术语原文</span>
              <input value={pendingGlossaryDelete.source} readOnly />
            </label>

            <div className="settings-actions">
              <button
                className="secondary"
                onClick={() => setPendingGlossaryDelete(null)}
              >
                取消
              </button>
              <button onClick={confirmRemoveGlossaryTerm}>确认删除</button>
            </div>
          </aside>
        </div>
      ) : null}

      {pendingHistoryRevert ? (
        <div className="settings-overlay" onClick={() => setPendingHistoryRevert(null)}>
          <aside
            className="settings-panel confirm-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>回退到历史版本</h3>
            </div>

            <p className="muted">
              是否回退到这条历史记录对应的版本？当前条目的内容会恢复为当时修改前的状态。
            </p>

            <label className="field">
              <span>历史记录</span>
              <textarea rows={3} value={pendingHistoryRevert.detail} readOnly />
            </label>
            <label className="field">
              <span>时间</span>
              <input value={formatTime(pendingHistoryRevert.createdAt)} readOnly />
            </label>

            <div className="settings-actions">
              <button className="secondary" onClick={() => setPendingHistoryRevert(null)}>
                取消
              </button>
              <button onClick={revertHistoryItem}>确认回退</button>
            </div>
          </aside>
        </div>
      ) : null}

      {pendingSourceEdit ? (
        <div className="settings-overlay" onClick={cancelPendingSourceEdit}>
          <aside
            className="settings-panel confirm-panel"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="panel-head">
              <h3>确认修改原文</h3>
            </div>

            <p className="muted">
              原文是对照翻译的基准内容。确认后会直接覆盖当前条目的原文，请确认这次调整是有意的。
            </p>

            <label className="field">
              <span>当前原文</span>
              <textarea rows={4} value={pendingSourceEdit.previousValue} readOnly />
            </label>
            <label className="field">
              <span>修改后原文</span>
              <textarea rows={4} value={pendingSourceEdit.nextValue} readOnly />
            </label>

            <div className="settings-actions">
              <button className="secondary" onClick={cancelPendingSourceEdit}>
                取消
              </button>
              <button onClick={applyPendingSourceEdit}>确认修改</button>
            </div>
          </aside>
        </div>
      ) : null}
    </div>
  );
}
