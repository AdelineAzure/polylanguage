export type TranslationStatus =
  | 'empty'
  | 'normal'
  | 'pending'
  | 'confirmed'
  | 'edited'
  | 'ai'
  | 'imported';

export interface LanguageOption {
  code: string;
  label: string;
}

export interface TranslationRow {
  id: string;
  filePath: string;
  sourceFilePath: string;
  key: string;
  source: string;
  target: string;
  status: TranslationStatus;
  updatedAt: string | null;
}

export interface TermItem {
  id: string;
  source: string;
  targets: Record<string, string>;
  note: string;
  updatedAt: string;
  usageCount: number;
}

export interface ResolvedTermItem extends TermItem {
  target: string;
}

export interface TermMatch extends ResolvedTermItem {
  score: number;
}

export interface FolderOperationSnapshot {
  kind: 'import' | 'export';
  localeCode?: string;
  entries: Array<{
    path: string;
    beforeExists: boolean;
    beforeContent: unknown;
  }>;
}

export interface AiPromptSlotValue {
  token: string;
  label: string;
  value: string;
}

export interface AiChatHistoryDetail {
  kind: 'chat' | 'alternatives';
  title: string;
  accountName: string;
  providerLabel: string;
  model: string;
  promptTitle: string;
  sourceLocale: string;
  targetLocale: string;
  selectedRowIds: string[];
  selectedEntryCount: number;
  selectedEntriesSummary: string;
  selectedTermsSummary: string;
  slotValues: AiPromptSlotValue[];
  baseSystemPrompt: string;
  presetSystemPrompt: string;
  systemPrompt: string;
  userPrompt: string;
  question: string;
  answer: string;
  notes?: string;
  alternatives?: string[];
}

export interface HistoryItem {
  id: string;
  type:
    | 'workspace'
    | 'import'
    | 'export'
    | 'ai'
    | 'term'
    | 'edit'
    | 'settings';
  title: string;
  detail: string;
  createdAt: string;
  rowId?: string;
  filePath?: string;
  sourceValue?: string;
  targetValue?: string;
  previousSourceValue?: string;
  previousTargetValue?: string;
  sourceLocaleCode?: string;
  targetLocaleCode?: string;
  previousStatus?: TranslationStatus;
  nextStatus?: TranslationStatus;
  folderSnapshot?: FolderOperationSnapshot;
  aiChatDetail?: AiChatHistoryDetail;
}

export interface AiAccount {
  id: string;
  providerId: string;
  name: string;
  baseUrl: string;
  apiKey: string;
  model: string;
  systemPrompt: string;
  chatDefaultPrompt: string;
  chatShorterPrompt: string;
  chatOfficialPrompt: string;
  chatFriendlyPrompt: string;
}

export interface PromptDraft {
  key: string;
  source: string;
  systemPrompt: string;
  userPrompt: string;
  matchedTerms: TermMatch[];
  slotValues?: Record<string, string>;
}

export interface WorkspaceState {
  projectName: string;
  sourceLocale: string;
  targetLocale: string;
  customLanguages: LanguageOption[];
  languageOrder?: string[];
  lastUploadLocale?: string;
  fileMappings?: Record<string, string>;
  sourceFolderName: string;
  targetFolderName: string;
  rows: TranslationRow[];
  activeDocumentPath: string | null;
  selectedEntryId: string | null;
}

export interface PersistedWorkspaceBundle {
  workspaceState: WorkspaceState;
  history: HistoryItem[];
  terms: TermItem[];
  accounts: AiAccount[];
  activeAccountId: string | null;
}

export interface WorkspaceFile {
  path: string;
  size: number;
  updatedAt: string;
}
