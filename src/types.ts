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
  previousStatus?: TranslationStatus;
  nextStatus?: TranslationStatus;
}

export interface AiAccount {
  id: string;
  providerId: string;
  name: string;
  baseUrl: string;
  apiKey: string;
  model: string;
  systemPrompt: string;
}

export interface PromptDraft {
  key: string;
  source: string;
  systemPrompt: string;
  userPrompt: string;
  matchedTerms: TermMatch[];
}

export interface WorkspaceState {
  projectName: string;
  sourceLocale: string;
  targetLocale: string;
  customLanguages: LanguageOption[];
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
