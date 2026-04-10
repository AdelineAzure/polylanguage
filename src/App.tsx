import {
  ChangeEvent,
  startTransition,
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
  requestAiTranslation,
} from './lib/ai';
import {
  exportGlossaryWorkbook,
  importGlossaryWorkbook,
} from './lib/excel';
import {
  clearWorkspaceHandle,
  ensureWorkspaceFolders,
  ensureLocaleFolder,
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
  AiAccount,
  HistoryItem,
  LanguageOption,
  PersistedWorkspaceBundle,
  PromptDraft,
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
  | 'search'
  | 'help';
type ChatMessage = {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  createdAt: string;
};

type SearchMode = 'all' | 'string' | 'term' | 'file';
type SearchStatusFilter = 'all' | TranslationStatus;
type TranslationFilter = 'all' | 'empty' | 'normal' | 'pending' | 'confirmed';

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

const MODEL_OPTIONS = ['gpt-5.4', 'gpt-5.3'];

const DEFAULT_SYSTEM_PROMPT =
  'You are a senior localization specialist. Translate carefully, keep terminology consistent, and only return JSON with keys translation, notes, and usedTerms.';

const DEFAULT_ACCOUNT: AiAccount = {
  id: crypto.randomUUID(),
  name: 'Default AI',
  baseUrl: 'https://api.openai.com',
  apiKey: '',
  model: MODEL_OPTIONS[0],
  systemPrompt: DEFAULT_SYSTEM_PROMPT,
};

const DEFAULT_WORKSPACE_STATE: WorkspaceState = {
  projectName: 'poly language workspace',
  sourceLocale: 'en',
  targetLocale: 'zh',
  customLanguages: [],
  lastUploadLocale: 'zh',
  fileMappings: {},
  sourceFolderName: '',
  targetFolderName: '',
  rows: [],
  activeDocumentPath: null,
  selectedEntryId: null,
};

const PAGE_LABELS: Array<{ id: AppPage; label: string }> = [
  { id: 'documentTranslation', label: '整篇翻译' },
  { id: 'singleTranslation', label: '单独翻译' },
  { id: 'glossary', label: '术语库' },
  { id: 'search', label: '搜索' },
  { id: 'help', label: '帮助' },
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
          const target = isSourceTargetMode
            ? source
            : document.targetFlat[key] ?? previous?.target ?? '';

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
): FileTreeNode[] {
  if (!documents.length) {
    return [];
  }

  const root: FileTreeNode = {
    id: `folder:locale:${locale}`,
    name: getLocaleDisplayName(locale, languages),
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

  const delta = target.length - source.length;
  if (delta > 7) {
    return 'danger';
  }
  if (delta >= 4) {
    return 'warn';
  }
  return 'good';
}

function getLengthSummary(source: string, target: string) {
  return `${source.length} / ${target.length}`;
}

export default function App() {
  const uploadFileInputRef = useRef<HTMLInputElement | null>(null);
  const uploadFolderInputRef = useRef<HTMLInputElement | null>(null);
  const glossaryImportInputRef = useRef<HTMLInputElement | null>(null);
  const persistTimerRef = useRef<number | null>(null);
  const isHydratedRef = useRef(false);
  const folderInputProps = {
    webkitdirectory: '',
    directory: '',
    multiple: true,
  } as unknown as Record<string, string | boolean>;

  const [page, setPage] = useState<AppPage>('documentTranslation');
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [workspaceState, setWorkspaceState] =
    useState<WorkspaceState>(DEFAULT_WORKSPACE_STATE);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [terms, setTerms] = useState<TermItem[]>(mergeDefaultTerms([]));
  const [accounts, setAccounts] = useState<AiAccount[]>([DEFAULT_ACCOUNT]);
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
  const [fileTreeSearch, setFileTreeSearch] = useState('');
  const [search, setSearch] = useState('');
  const [translationFilter, setTranslationFilter] =
    useState<TranslationFilter>('all');
  const [globalSearch, setGlobalSearch] = useState('');
  const [submittedSearch, setSubmittedSearch] = useState('');
  const [searchMode, setSearchMode] = useState<SearchMode>('all');
  const [searchStatusFilter, setSearchStatusFilter] =
    useState<SearchStatusFilter>('all');
  const [glossarySearch, setGlossarySearch] = useState('');
  const [selectedRowIds, setSelectedRowIds] = useState<string[]>([]);
  const [promptDraft, setPromptDraft] = useState<PromptDraft | null>(null);
  const [feedback, setFeedback] = useState(
    '导入源语言和目标语言文件夹后，就可以开始按键名对照翻译。',
  );
  const [lastSavedAt, setLastSavedAt] = useState<string | null>(null);
  const [isBusy, setIsBusy] = useState(false);
  const [batchProgress, setBatchProgress] = useState('');
  const [chatInput, setChatInput] = useState('');
  const [chatMessages, setChatMessages] = useState<ChatMessage[]>([]);
  const [aiNaturalPrompt, setAiNaturalPrompt] = useState('');
  const [selectedRecommendedTermIds, setSelectedRecommendedTermIds] = useState<
    string[]
  >([]);
  const [currentAiAlternatives, setCurrentAiAlternatives] = useState<string[]>([]);
  const [currentAiNotes, setCurrentAiNotes] = useState('');
  const [batchSuggestions, setBatchSuggestions] = useState<BatchSuggestion[]>([]);
  const [glossaryVisibleLocales, setGlossaryVisibleLocales] = useState<string[]>(
    SUPPORTED_LANGUAGES.map((language) => language.code),
  );
  const [historyExpanded, setHistoryExpanded] = useState(false);
  const [showAllHistory, setShowAllHistory] = useState(false);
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

  const deferredSearch = useDeferredValue(search);
  const deferredSubmittedSearch = useDeferredValue(submittedSearch);
  const deferredGlossarySearch = useDeferredValue(glossarySearch);
  const directoryPickerSupported =
    typeof window !== 'undefined' && 'showDirectoryPicker' in window;

  const activeAccount =
    accounts.find((account) => account.id === activeAccountId) ?? accounts[0];

  const availableLanguages = useMemo(
    () => mergeLanguageOptions(SUPPORTED_LANGUAGES, workspaceState.customLanguages),
    [workspaceState.customLanguages],
  );

  const workspaceTargetLocales = useMemo(() => {
    const localeCodes = workspaceLocaleCodes.length
      ? workspaceLocaleCodes
      : availableLanguages.map((language) => language.code);
    const next = [...new Set([workspaceState.sourceLocale, ...localeCodes])];
    return next;
  }, [availableLanguages, workspaceLocaleCodes, workspaceState.sourceLocale]);

  const isOriginalTargetMode =
    workspaceState.targetLocale === workspaceState.sourceLocale;

  const uploadLocaleOptions = useMemo(
    () =>
      [...new Set([...workspaceLocaleCodes, ...availableLanguages.map((language) => language.code)])],
    [availableLanguages, workspaceLocaleCodes],
  );

  const documents = useMemo(
    () => groupRowsByDocument(workspaceState.rows),
    [workspaceState.rows],
  );

  const filteredDocuments = useMemo(() => {
    const query = fileTreeSearch.trim().toLowerCase();
    return documents.filter((document) =>
      query ? document.filePath.toLowerCase().includes(query) : true,
    );
  }, [documents, fileTreeSearch]);

  const fileTree = useMemo(
    () =>
      buildFileTree(
        filteredDocuments,
        workspaceState.targetLocale,
        availableLanguages,
      ),
    [availableLanguages, filteredDocuments, workspaceState.targetLocale],
  );

  const activeDocumentPath =
    workspaceState.activeDocumentPath ?? documents[0]?.filePath ?? null;

  const visibleRows = useMemo(() => {
    const query = deferredSearch.trim().toLowerCase();
    return workspaceState.rows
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
      )
      .sort((left, right) => left.key.localeCompare(right.key));
  }, [activeDocumentPath, deferredSearch, translationFilter, workspaceState.rows]);

  const selectedEntry =
    workspaceState.rows.find((row) => row.id === workspaceState.selectedEntryId) ||
    visibleRows[0] ||
    null;

  const globalSearchResults = useMemo(() => {
    const query = deferredSubmittedSearch.trim();
    if (!query) {
      return [];
    }

    const fileResults: GlobalSearchResult[] =
      searchMode === 'string' || searchMode === 'term'
        ? []
        : documents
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
              searchStatusFilter === 'all' ? true : row.status === searchStatusFilter,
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
    documents,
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
    () => workspaceState.rows.filter((row) => selectedRowIds.includes(row.id)),
    [selectedRowIds, workspaceState.rows],
  );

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

  useEffect(() => {
    void restoreWorkspace();
  }, []);

  useEffect(() => {
    if (!selectedEntry) {
      setPromptDraft(null);
      return;
    }

    const nextDraft = createPromptFromRow({
      row: selectedEntry,
      sourceLocale: workspaceState.sourceLocale,
      targetLocale: workspaceState.targetLocale,
      matchedTerms:
        selectedRecommendedTerms.length > 0
          ? selectedRecommendedTerms
          : recommendedTerms,
    });

    setPromptDraft((current) =>
      current?.key === selectedEntry.key &&
      current.source === selectedEntry.source &&
      current.userPrompt === nextDraft.userPrompt &&
      current.systemPrompt === (activeAccount?.systemPrompt || nextDraft.systemPrompt)
        ? current
        : {
            ...nextDraft,
            systemPrompt: activeAccount?.systemPrompt || nextDraft.systemPrompt,
          },
    );
  }, [
    activeAccount?.systemPrompt,
    selectedEntry,
    recommendedTerms,
    selectedRecommendedTerms,
    workspaceState.sourceLocale,
    workspaceState.targetLocale,
  ]);

  useEffect(() => {
    setSourceDraft(selectedEntry?.source || '');
    setTargetDraft(selectedEntry?.target || '');
  }, [selectedEntry?.id, selectedEntry?.source, selectedEntry?.target]);

  useEffect(() => {
    setSelectedRecommendedTermIds(recommendedTerms.map((term) => term.id));
    setCurrentAiAlternatives([]);
    setCurrentAiNotes('');
  }, [recommendedTerms, selectedEntry?.id]);

  useEffect(() => {
    if (!isTranslationPage(page) || !workspaceState.selectedEntryId) {
      return;
    }

    const timer = window.setTimeout(() => {
      const target = document.getElementById(`entry-${workspaceState.selectedEntryId}`);
      target?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }, 80);

    return () => window.clearTimeout(timer);
  }, [activeDocumentPath, page, workspaceState.selectedEntryId]);

  useEffect(() => {
    const availableCodes = new Set(availableLanguages.map((language) => language.code));
    setGlossaryVisibleLocales((current) => {
      const next = current.filter((code) => availableCodes.has(code));
      return next.length ? next : availableLanguages.map((language) => language.code);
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
  }, [accounts, activeAccountId, history, terms, workspaceHandle, workspaceState, workspaceStatus]);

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
    const storedAccounts = await readJsonFile<{
      activeAccountId: string | null;
      items: AiAccount[];
    }>(handle, ['.poly-language', 'accounts.json'], {
      activeAccountId: DEFAULT_ACCOUNT.id,
      items: [DEFAULT_ACCOUNT],
    });

    const normalizedTerms = mergeDefaultTerms(
      storedTerms.map((term) => normalizeStoredTerm(term as TermItem & { target?: string })),
    );
    const localeFolders = await listLocaleFolders(handle);

    const customLanguages = mergeLanguageOptions(
      workspace.customLanguages || [],
    ).filter(
      (language) =>
        !SUPPORTED_LANGUAGES.some((item) => item.code === language.code),
    );
    const localeOptions = mergeLanguageOptions(SUPPORTED_LANGUAGES, customLanguages);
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

    const [sourceDocuments, rawTargetDocuments] = await Promise.all([
      readLocaleDocuments(handle, nextSourceLocale),
      nextSourceLocale === nextTargetLocale
        ? Promise.resolve([] as Array<{ filePath: string; flat: Record<string, string> }>)
        : readLocaleDocuments(handle, nextTargetLocale),
    ]);
    const targetDocuments =
      nextSourceLocale === nextTargetLocale
        ? sourceDocuments
        : await ensureTargetLocaleDocuments(
            handle,
            nextTargetLocale,
            sourceDocuments,
            rawTargetDocuments,
          );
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
      setAccounts(storedAccounts.items.length ? storedAccounts.items : [DEFAULT_ACCOUNT]);
      setActiveAccountId(
        storedAccounts.activeAccountId ??
          storedAccounts.items[0]?.id ??
          DEFAULT_ACCOUNT.id,
      );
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

  async function readLocaleDocuments(
    handle: FileSystemDirectoryHandle,
    locale: string,
  ) {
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
    sourceDocuments: Array<{ filePath: string; flat: Record<string, string> }>,
    targetDocuments: Array<{ filePath: string; flat: Record<string, string> }>,
  ) {
    const targetPaths = new Set(targetDocuments.map((document) => document.filePath));
    const createdDocuments: Array<{ filePath: string; flat: Record<string, string> }> = [];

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
    const isSourceTargetMode = sourceLocale === targetLocale;
    const targetDocuments = isSourceTargetMode
      ? sourceDocuments
      : await readLocaleDocuments(handle, targetLocale);
    const completedTargetDocuments = isSourceTargetMode
      ? targetDocuments
      : await ensureTargetLocaleDocuments(
          handle,
          targetLocale,
          sourceDocuments,
          targetDocuments,
        );
    const prepared = prepareMappedDocuments({
      sourceDocuments,
      targetDocuments: completedTargetDocuments,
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
    setHistory((current) => [item, ...current].slice(0, 200));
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
      ),
    );
    setFeedback(`${uploadLocale} 语言文件夹已更新。`);
    setUploadDrafts([]);
    setUploadConflicts([]);
    setUploadModalOpen(false);
  }

  function selectDocument(filePath: string) {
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
    nextPage: AppPage = rowId ? 'singleTranslation' : 'documentTranslation',
  ) {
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
      result.rowId ? 'singleTranslation' : 'documentTranslation',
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
    const previousRow = workspaceState.rows.find((row) => row.id === rowId) || null;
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

    if (previousRow[field] === value && previousRow.status === nextStatus) {
      return;
    }

    rememberUndoSnapshot(previousRow);
    setWorkspaceState((current) => ({
      ...current,
      rows: current.rows.map((row) =>
        row.id === rowId
          ? {
              ...row,
              [field]: value,
              status: nextStatus,
              updatedAt: new Date().toISOString(),
            }
          : row,
      ),
    }));
  }

  function updateRowReviewStatus(
    rowId: string,
    nextDisplayStatus: 'normal' | 'pending' | 'confirmed',
  ) {
    const previousRow = workspaceState.rows.find((row) => row.id === rowId) || null;
    if (!previousRow) {
      return;
    }

    const nextStatus =
      nextDisplayStatus === 'normal'
        ? previousRow.target.trim()
          ? 'edited'
          : 'empty'
        : nextDisplayStatus;

    if (previousRow.status === nextStatus) {
      return;
    }

    rememberUndoSnapshot(previousRow);
    setWorkspaceState((current) => ({
      ...current,
      rows: current.rows.map((row) =>
        row.id === rowId
          ? {
              ...row,
              status: nextStatus,
              updatedAt: new Date().toISOString(),
            }
          : row,
      ),
    }));
    pushHistory(
      createHistoryItem(
        'edit',
        '更新条目状态',
        `${previousRow.filePath} / ${previousRow.key} 已标记为${
          nextDisplayStatus === 'normal'
            ? '正常'
            : nextDisplayStatus === 'pending'
              ? '待定'
              : '已确定'
        }。`,
      ),
    );
  }

  function undoLastChange() {
    const snapshot = undoStack[0];
    if (!snapshot) {
      setFeedback('当前没有可撤回的操作。');
      return;
    }

    setUndoStack((current) => current.slice(1));
    setWorkspaceState((current) => ({
      ...current,
      rows: current.rows.map((row) =>
        row.id === snapshot.rowId
          ? {
              ...row,
              source: snapshot.previousSource,
              target: snapshot.previousTarget,
              status: snapshot.previousStatus,
              updatedAt: new Date().toISOString(),
            }
          : row,
      ),
    }));
    pushHistory(createHistoryItem('edit', '撤回修改', '已撤回最近一次条目修改。'));
    setFeedback('已撤回上一次修改。');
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

    updateRowValue(pendingSourceEdit.rowId, 'source', pendingSourceEdit.nextValue);
    pushHistory(
      createHistoryItem('edit', '修改原文', '已确认更新当前条目的原文内容。'),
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
      createPromptFromRow({
        row,
        sourceLocale: workspaceState.sourceLocale,
        targetLocale: workspaceState.targetLocale,
        matchedTerms: recommendTerms(row, terms, workspaceState.targetLocale),
      });

    setIsBusy(true);
    try {
      const result = await requestAiTranslation({
        account: activeAccount,
        systemPrompt: currentDraft.systemPrompt,
        userPrompt: currentDraft.userPrompt,
      });

      rememberUndoSnapshot(row);
      setWorkspaceState((current) => ({
        ...current,
        rows: current.rows.map((item) =>
          item.id === row.id
            ? {
                ...item,
                target: result.translation,
                status: 'ai',
                updatedAt: new Date().toISOString(),
              }
            : item,
        ),
      }));

      pushHistory(
        createHistoryItem(
          'ai',
          'AI 翻译',
          `${row.filePath} / ${row.key} 已生成建议译文。`,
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

    setBatchProgress(`正在翻译当前文件 ${visibleRows.length} 个条目`);
    try {
      for (let index = 0; index < visibleRows.length; index += 1) {
        const row = visibleRows[index];
        setBatchProgress(`AI 翻译 ${index + 1}/${visibleRows.length}: ${row.key}`);
        await translateOneRow(row);
      }
      setFeedback('当前文件已批量翻译完成。');
    } catch (error) {
      console.error(error);
      setFeedback(error instanceof Error ? error.message : '当前文件批量翻译失败。');
    } finally {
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
      const answer = await requestAiChat({
        account: activeAccount,
        systemPrompt:
          'You are a localization collaborator. Explain terminology choices, translation risks, and style suggestions clearly.',
        userPrompt: [
          `Source locale: ${workspaceState.sourceLocale}`,
          `Target locale: ${workspaceState.targetLocale}`,
          `Selected glossary terms: ${
            selectedRecommendedTerms.length
              ? selectedRecommendedTerms
                  .map((term) => `${term.source} => ${term.target}`)
                  .join('; ')
              : 'None'
          }`,
          'Selected entries:',
          buildChatContext(selectedRows),
          'User question:',
          question,
        ].join('\n\n'),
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
      pushHistory(
        createHistoryItem(
          'ai',
          'AI 对话',
          `已基于 ${selectedRows.length} 个条目与 AI 对话。`,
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
      await writeJsonFile(
        workspaceHandle,
        [
          '.poly-language',
          'exports',
          workspaceState.targetLocale,
          ...splitPath(activeDocumentPath),
        ],
        buildDocumentJson(documentRows, 'target'),
      );
      await refreshWorkspaceFileList(workspaceHandle);
    }

    pushHistory(
      createHistoryItem(
        'export',
        '导出当前文件',
        `${activeDocumentPath} 已导出，并按键名原样匹配。`,
      ),
    );
    setFeedback(`${activeDocumentPath} 已导出。`);
  }

  function updateActiveAccount(patch: Partial<AiAccount>) {
    if (!activeAccount) {
      return;
    }
    setAccounts((current) =>
      current.map((account) =>
        account.id === activeAccount.id ? { ...account, ...patch } : account,
      ),
    );
  }

  function addCustomLanguage() {
    const code = languageDraft.code.trim().toLowerCase();
    const label = languageDraft.label.trim();

    if (!code || !label) {
      setFeedback('请在设置中填写语言代码和语言名称。');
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
    }));
    setGlossaryVisibleLocales((current) => [...current, code]);
    setLanguageDraft({ code: '', label: '' });
    setFeedback(`${label} (${code}) 已加入语言列表。`);
    pushHistory(
      createHistoryItem('settings', '新增语言', `已新增语言 ${label} (${code})。`),
    );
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

  function removeGlossaryTerm(termId: string) {
    setTerms((current) => current.filter((term) => term.id !== termId));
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
    const draft = createPromptFromRow({
      row: selectedEntry,
      sourceLocale: workspaceState.sourceLocale,
      targetLocale: workspaceState.targetLocale,
      matchedTerms,
    });

    setIsBusy(true);
    try {
      const result = await requestAiAlternatives({
        account: activeAccount,
        systemPrompt: draft.systemPrompt,
        userPrompt: draft.userPrompt,
      });
      setCurrentAiAlternatives(result.alternatives);
      setCurrentAiNotes(result.notes);
      pushHistory(
        createHistoryItem(
          'ai',
          '生成候选译文',
          `${selectedEntry.filePath} / ${selectedEntry.key} 已生成 ${result.alternatives.length} 条候选建议。`,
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

    setTargetDraft(value);
    updateRowValue(selectedEntry.id, 'target', value, 'edited');
    pushHistory(
      createHistoryItem(
        'edit',
        '采用候选译文',
        `${selectedEntry.filePath} / ${selectedEntry.key} 已采用候选译文。`,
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
        const draft = createPromptFromRow({
          row,
          sourceLocale: workspaceState.sourceLocale,
          targetLocale: workspaceState.targetLocale,
          matchedTerms: recommendTerms(row, terms, workspaceState.targetLocale, 5),
        });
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
    updateRowValue(rowId, 'target', value, 'edited');
    setBatchSuggestions((current) => current.filter((item) => item.rowId !== rowId));
    pushHistory(createHistoryItem('edit', '写入批量建议', `已写入 1 条批量建议。`));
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
      return [...current, localeCode];
    });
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

    const renderTree = (nodes: FileTreeNode[], depth = 0): ReactNode[] =>
      nodes.flatMap((node) => {
        if (node.kind === 'folder') {
          return [
            <div
              key={node.id}
              className="tree-node tree-folder"
              style={{ paddingLeft: `${depth * 16 + 10}px` }}
            >
              <span className="tree-icon">▾</span>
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
            <span className="tree-icon">◇</span>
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
      <main className={`workspace-layout translation-page ${isSingleMode ? 'single-mode' : 'document-mode'}`}>
        <section className="panel docs-panel">
          <div className="panel-head">
            <div>
              <h3 className="section-title">
                文件夹树与历史记录
                <InfoHint text="上方支持上传文件、上传文件夹、选择工作文件夹和下载；中间显示文件夹树；下方可展开查看最近历史记录。" />
              </h3>
            </div>
          </div>

          <div className="stack-card">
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
                  ⌘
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
          </div>

          <div className="document-tree">
            {documents.length === 0 ? (
              <div className="empty-state compact">
                <p>连接工作文件夹后，这里显示当前目标语言文件夹下的 JSON 文件。</p>
              </div>
            ) : (
              renderTree(fileTree)
            )}
          </div>

          <div className="history-block">
            <div className="panel-head compact-head">
              <h4 className="section-title">
                历史记录
                <InfoHint text="默认收起，仅展示最近 3 条；点击省略按钮可展开更多。当前仅展示最近操作记录。" />
              </h4>
              <div className="button-row compact-row">
                <button
                  className="secondary mini-button"
                  onClick={() => setHistoryExpanded((current) => !current)}
                >
                  {historyExpanded ? '收起' : '展开'}
                </button>
                {historyExpanded && history.length > 3 ? (
                  <button
                    className="secondary mini-button"
                    onClick={() => setShowAllHistory((current) => !current)}
                  >
                    {showAllHistory ? '收起更多' : '…'}
                  </button>
                ) : null}
              </div>
            </div>
            {historyExpanded ? (
              <div className="history-list compact-history-list side-history-list">
                {(showAllHistory ? history : history.slice(0, 3)).map((item) => (
                  <div key={item.id} className="history-card">
                    <strong>{item.title}</strong>
                    <p>{item.detail}</p>
                    <small className="muted">{formatTime(item.createdAt)}</small>
                  </div>
                ))}
                {history.length === 0 ? (
                  <p className="muted">导入、导出、AI 翻译和工作区操作会记录在这里。</p>
                ) : null}
              </div>
            ) : null}
          </div>
        </section>

        <section className="panel compare-panel">
          <div className="panel-head">
            <div>
              <h3 className="section-title">
                {isSingleMode ? '单独翻译' : '整篇翻译'}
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
              {isSingleMode ? (
                <>
                  <button
                    className="secondary"
                    onClick={() => selectedEntry?.filePath && selectDocument(selectedEntry.filePath)}
                    disabled={!selectedEntry}
                  >
                    定位当前文件
                  </button>
                  <button
                    className="secondary"
                    onClick={() => void translateCurrentRow()}
                    disabled={!selectedEntry || isBusy || isOriginalTargetMode}
                  >
                    直接翻译当前条目
                  </button>
                </>
              ) : (
                <>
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
                  <button
                    className="secondary"
                    onClick={() => void translateSelectedRows()}
                    disabled={!selectedRows.length || isBusy || isOriginalTargetMode}
                  >
                    翻译已选
                  </button>
                  <button
                    className="secondary"
                    onClick={() => void translateVisibleRows()}
                    disabled={!visibleRows.length || isBusy || isOriginalTargetMode}
                  >
                    翻译当前文件
                  </button>
                </>
              )}
            </div>
          </div>

          <div className="status-strip">
            <span>{feedback}</span>
            <span>
              {lastSavedAt ? `最近保存：${formatTime(lastSavedAt)}` : '尚未写入工作区'}
            </span>
          </div>
          {batchProgress ? <div className="batch-progress">{batchProgress}</div> : null}

          {isSingleMode ? (
            <>
              <div className="translation-tools-row">
                <label className="field inline-search">
                  <span>定位当前文件条目</span>
                  <input
                    type="search"
                    value={search}
                    onChange={(event) => setSearch(event.target.value)}
                    placeholder="按键名 / 原文 / 译文快速定位"
                  />
                </label>
                <label className="field compact-field">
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
                <div className="translation-meta-chip">
                  <span>字符对照</span>
                  <strong>{selectedLengthText}</strong>
                </div>
                <button className="secondary" onClick={clearSelectedRows}>
                  清空选择
                </button>
              </div>

              <div className="translation-list wide-list compact-entry-list">
                {visibleRows.length === 0 ? (
                  <div className="empty-state compact">
                    <p>选择一个 JSON 文件后，这里会按键名展示源文案和目标文案对照。</p>
                  </div>
                ) : (
                  visibleRows.map((row) => (
                    <div
                      id={`entry-${row.id}`}
                      key={row.id}
                      className={`entry-card ${selectedEntry?.id === row.id ? 'active' : ''}`}
                      onClick={() => selectRow(row.id)}
                    >
                      <div className="entry-head">
                        <label className="checkline">
                          <input
                            type="checkbox"
                            checked={selectedRowIds.includes(row.id)}
                            onChange={() => toggleRowSelection(row.id)}
                          />
                          <span>{row.filePath.split('/').pop()}</span>
                        </label>
                        <button className="link-button" onClick={() => selectRow(row.id)}>
                          查看
                        </button>
                      </div>
                      <p className="entry-source">{row.source || '暂无源文案'}</p>
                      <p className="entry-key">{row.key}</p>
                      <p className="entry-target">{row.target || '暂无目标文案'}</p>
                    </div>
                  ))
                )}
              </div>

              {selectedEntry ? (
                <div className="editor-card single-editor-card">
                  <div className="editor-meta">
                    <div>
                      <span>文件</span>
                      <strong>{selectedEntry.filePath}</strong>
                    </div>
                    <div>
                      <span>键名</span>
                      <strong>{selectedEntry.key}</strong>
                    </div>
                  </div>
                  <label className="field">
                    <span>源文案</span>
                    <textarea
                      rows={5}
                      value={sourceDraft}
                      onChange={(event) => setSourceDraft(event.target.value)}
                      onBlur={confirmSourceDraft}
                    />
                  </label>
                  <label className="field">
                    <span>目标文案</span>
                    <textarea
                      rows={6}
                      value={targetDraft}
                      disabled={isOriginalTargetMode}
                      onChange={(event) => {
                        const nextValue = event.target.value;
                        setTargetDraft(nextValue);
                        updateRowValue(selectedEntry.id, 'target', nextValue);
                      }}
                    />
                  </label>

                  <div className="recommend-card">
                    <div className="panel-head compact-head">
                      <h4 className="section-title">
                        AI 建议提示词
                        <InfoHint text="这里可以继续编辑当前条目的系统提示词和用户提示词。" />
                      </h4>
                    </div>
                    {promptDraft ? (
                      <>
                        <label className="field">
                          <span>系统提示词</span>
                          <textarea
                            rows={4}
                            value={promptDraft.systemPrompt}
                            onChange={(event) =>
                              setPromptDraft((current) =>
                                current
                                  ? { ...current, systemPrompt: event.target.value }
                                  : current,
                              )
                            }
                          />
                        </label>
                        <label className="field">
                          <span>用户提示词</span>
                          <textarea
                            rows={9}
                            value={promptDraft.userPrompt}
                            onChange={(event) =>
                              setPromptDraft((current) =>
                                current
                                  ? { ...current, userPrompt: event.target.value }
                                  : current,
                              )
                            }
                          />
                        </label>
                      </>
                    ) : null}
                  </div>
                </div>
              ) : null}
            </>
          ) : (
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
                <div className="document-toolbar-chip">
                  <span>当前文件</span>
                  <strong>{activeDocumentLabel}</strong>
                </div>
                <div
                  className={`document-toolbar-chip document-length-chip ${selectedLengthTone}`}
                >
                  <span>字符对照</span>
                  <strong>{selectedLengthText}</strong>
                </div>
                <div className="document-toolbar-chip document-count-chip">
                  <span>已选 / 可见</span>
                  <strong>{`${selectedRowIds.length} / ${visibleRows.length}`}</strong>
                </div>
                <button
                  className="secondary document-undo-button"
                  onClick={undoLastChange}
                  disabled={!undoStack.length}
                >
                  撤回
                </button>
              </div>

              <div className="document-table-shell">
                <div className="document-table-header">
                  <span />
                  <span>源字符串</span>
                  <span>译文</span>
                  <span>状态</span>
                </div>

                <div className="document-table-body">
                  {visibleRows.length === 0 ? (
                    <div className="empty-state compact document-table-empty">
                      <p>选择一个 JSON 文件后，这里会按条目展示源文案和目标文案。</p>
                    </div>
                  ) : (
                    visibleRows.map((row) => {
                      const statusMeta = getRowStatusMeta(row.status, row.target);
                      const suggestion = batchSuggestionMap.get(row.id);
                      const lengthTone = getLengthTone(row.source, row.target);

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
                            <input
                              type="checkbox"
                              checked={selectedRowIds.includes(row.id)}
                              onChange={() => toggleRowSelection(row.id)}
                            />
                            <span
                              className={`document-row-indicator ${statusMeta.displayStatus}`}
                            >
                              {statusMeta.icon}
                            </span>
                          </div>

                          <div className="document-row-source">
                            <p className="document-row-value">
                              {row.source || '暂无源文案'}
                            </p>
                            <small className="document-row-key">{row.key}</small>
                          </div>

                          <div className="document-row-target">
                            <textarea
                              className={`document-target-input ${statusMeta.displayStatus}`}
                              rows={Math.min(
                                4,
                                Math.max(
                                  2,
                                  Math.max(
                                    row.source.split('\n').length,
                                    (row.target || ' ').split('\n').length,
                                  ),
                                ),
                              )}
                              value={row.target}
                              disabled={isOriginalTargetMode}
                              placeholder={
                                isOriginalTargetMode ? '原文模式下不需要翻译' : '输入译文'
                              }
                              onClick={(event) => event.stopPropagation()}
                              onFocus={() => selectRow(row.id)}
                              onChange={(event) =>
                                updateRowValue(row.id, 'target', event.target.value)
                              }
                            />
                            <div className="document-row-subline">
                              {suggestion ? (
                                <button
                                  className="ghost-suggestion-pill"
                                  onClick={(event) => {
                                    event.stopPropagation();
                                    applyBatchSuggestion(row.id, suggestion.translation);
                                  }}
                                >
                                  写入候选
                                </button>
                              ) : (
                                <span className="document-row-path">{row.filePath}</span>
                              )}
                            </div>
                          </div>

                          <div className="document-row-status">
                            <span
                              className={`document-status-pill ${statusMeta.displayStatus}`}
                            >
                              {statusMeta.label}
                            </span>
                            <span className={`document-length-pill ${lengthTone}`}>
                              {getLengthSummary(row.source, row.target)}
                            </span>
                            <div className="document-review-actions">
                              <button
                                className={`secondary mini-status-button ${
                                  statusMeta.displayStatus === 'normal' ? 'is-active' : ''
                                }`}
                                onClick={(event) => {
                                  event.stopPropagation();
                                  updateRowReviewStatus(row.id, 'normal');
                                }}
                                disabled={isOriginalTargetMode}
                              >
                                正常
                              </button>
                              <button
                                className={`secondary mini-status-button ${
                                  statusMeta.displayStatus === 'pending' ? 'is-active' : ''
                                }`}
                                onClick={(event) => {
                                  event.stopPropagation();
                                  updateRowReviewStatus(row.id, 'pending');
                                }}
                                disabled={isOriginalTargetMode}
                              >
                                待定
                              </button>
                              <button
                                className={`secondary mini-status-button ${
                                  statusMeta.displayStatus === 'confirmed' ? 'is-active' : ''
                                }`}
                                onClick={(event) => {
                                  event.stopPropagation();
                                  updateRowReviewStatus(row.id, 'confirmed');
                                }}
                                disabled={isOriginalTargetMode}
                              >
                                已定
                              </button>
                            </div>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            </div>
          )}
        </section>

        <section className="panel tools-panel">
          <div className="stack-section">
            <div className="panel-head">
              <h3 className="section-title">
                AI 建议
                <InfoHint text="这里集中展示术语推荐、候选译文、对话和当前文件的批量建议。" />
              </h3>
              <span>{selectedEntry ? selectedEntry.key : '未选中条目'}</span>
            </div>

            <div className="recommend-card">
              <div className="panel-head compact-head">
                <h4 className="section-title">
                  推荐术语
                  <InfoHint text="展示术语库中与当前条目最相关的术语，可点击选中后参与提示词拼接。" />
                </h4>
                <span>{selectedRecommendedTermIds.length} 已选</span>
              </div>
              <div className="button-row compact-row">
                <button className="secondary" onClick={selectAllRecommendedTerms}>
                  全选术语
                </button>
                <button className="secondary" onClick={clearRecommendedTerms}>
                  清空术语
                </button>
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
                      <strong>{term.source}</strong>
                      <span>{term.target}</span>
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
                    <div key={message.id} className={`chat-bubble ${message.role}`}>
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
    const tableTemplate = `220px repeat(${visibleLocales.length}, 180px) 96px`;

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
                <span>原文</span>
                {visibleLocales.map((localeCode) => (
                  <span key={localeCode}>
                    {getLanguageLabel(localeCode, availableLanguages)}
                  </span>
                ))}
                <span>操作</span>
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
                  <button className="ghost" onClick={() => removeGlossaryTerm(term.id)}>
                    删除
                  </button>
                </div>
              ))}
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
              <p>{`AI 网站：${activeAccount?.baseUrl || '未设置'}`}</p>
              <p>{`密钥：${maskKey(activeAccount?.apiKey || '')}`}</p>
              <p>{`工作文件夹：${workspaceFolderName || '未连接'}`}</p>
              <p>{`源语言 / 目标语言：${workspaceState.sourceLocale} -> ${workspaceState.targetLocale}`}</p>
            </article>

            <article className="help-card">
              <h4>翻译界面</h4>
              <p>先导入源语言文件夹，再导入目标语言文件夹。系统会按“相对文件路径 + 键名”精确匹配，不使用 AI 做匹配。</p>
              <p>顶部导航拆成“整篇翻译”和“单独翻译”两种工作模式，底层仍共用同一套翻译数据。</p>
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
              <p>导航栏使用暗色样式，包含菱形蓝紫渐变品牌图标、五个页面切换项、窄模型选择和两个无文字图标按钮。</p>
              <p>点击右上角图标按钮可以打开历史文件夹和设置，模型选择框会保持高亮，方便快速识别。</p>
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
              value={activeAccount?.model || MODEL_OPTIONS[0]}
              onChange={(event) => updateActiveAccount({ model: event.target.value })}
            >
              {MODEL_OPTIONS.map((option) => (
                <option key={option} value={option}>
                  {option}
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
            <span aria-hidden="true">⌘</span>
          </button>
          <button
            className="secondary mini-button icon-button"
            onClick={() => setSettingsOpen(true)}
            title="设置"
            aria-label="设置"
          >
            <span aria-hidden="true">⋯</span>
          </button>
        </div>
      </header>

      <section className="search-strip">
        <div className="search-strip-main search-strip-form">
          <label className="field">
            <span>搜索</span>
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
          <label className="field compact-field search-status-field">
            <span>状态</span>
            <select
              value={searchStatusFilter}
              onChange={(event) =>
                setSearchStatusFilter(event.target.value as SearchStatusFilter)
              }
            >
              <option value="all">全部</option>
              <option value="empty">未翻译</option>
              <option value="imported">已导入</option>
              <option value="edited">已编辑</option>
              <option value="ai">AI</option>
            </select>
          </label>
          <div className="search-action-wrap">
            <button onClick={executeGlobalSearch}>搜索</button>
          </div>
        </div>
        <div className="search-strip-meta">
          <span>{submittedSearch ? `最近搜索：${submittedSearch}` : '尚未执行搜索'}</span>
          <span>{`结果数：${globalSearchResults.length}`}</span>
        </div>
      </section>

      {page === 'documentTranslation' ? renderTranslationPage('document') : null}
      {page === 'singleTranslation' ? renderTranslationPage('single') : null}
      {page === 'glossary' ? renderGlossaryPage() : null}
      {page === 'search' ? renderSearchPage() : null}
      {page === 'help' ? renderHelpPage() : null}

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

      {settingsOpen ? (
        <div className="settings-overlay" onClick={() => setSettingsOpen(false)}>
          <aside className="settings-panel" onClick={(event) => event.stopPropagation()}>
            <div className="panel-head">
              <h3>设置</h3>
              <button className="ghost" onClick={() => setSettingsOpen(false)}>
                关闭
              </button>
            </div>

            <label className="field">
              <span>接口地址</span>
              <input
                value={activeAccount?.baseUrl || ''}
                onChange={(event) => updateActiveAccount({ baseUrl: event.target.value })}
                placeholder="https://api.openai.com"
              />
            </label>
            <label className="field">
              <span>密钥</span>
              <input
                value={activeAccount?.apiKey || ''}
                onChange={(event) => updateActiveAccount({ apiKey: event.target.value })}
                placeholder="sk-..."
              />
            </label>
            <label className="field">
              <span>系统提示词</span>
              <textarea
                rows={8}
                value={activeAccount?.systemPrompt || ''}
                onChange={(event) =>
                  updateActiveAccount({ systemPrompt: event.target.value })
                }
              />
            </label>

            <div className="settings-workspace-block">
              <div className="panel-head">
                <h4>新增语言</h4>
              </div>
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
                <button className="secondary" onClick={addCustomLanguage}>
                  新增语言
                </button>
                <span className="muted">
                  {workspaceState.customLanguages.length
                    ? workspaceState.customLanguages
                        .map((language) => `${language.label}`)
                        .join(' · ')
                    : '暂无自定义语言。'}
                </span>
              </div>
            </div>

            <div className="settings-workspace-block">
              <div className="panel-head">
                <h4>工作区概览</h4>
              </div>
              <div className="summary-bar settings-summary">
                <div className="summary-chip">
                  <span>文件夹</span>
                  <strong>{workspaceFolderName || '未连接'}</strong>
                </div>
                <div className="summary-chip">
                  <span>原文文件夹</span>
                  <strong>{workspaceState.sourceFolderName || '未导入'}</strong>
                </div>
                <div className="summary-chip">
                  <span>译文文件夹</span>
                  <strong>{workspaceState.targetFolderName || '未导入'}</strong>
                </div>
                <div className="summary-chip">
                  <span>JSON 文件</span>
                  <strong>{stats.documentsCount} 个</strong>
                </div>
              </div>
            </div>

            <div className="settings-actions">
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
              <button
                className="ghost"
                onClick={() => {
                  setSettingsOpen(false);
                  openWorkspacePanel();
                }}
              >
                打开历史文件夹
              </button>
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
