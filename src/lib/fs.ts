import { PersistedWorkspaceBundle, WorkspaceFile } from '../types';

const DATABASE_NAME = 'poly-language-workspace';
const STORE_NAME = 'handles';
const HANDLE_KEY = 'workspace-root';

function openDatabase() {
  return new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open(DATABASE_NAME, 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function runTransaction<T>(
  mode: IDBTransactionMode,
  callback: (store: IDBObjectStore) => IDBRequest<T>,
) {
  const db = await openDatabase();
  return new Promise<T>((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, mode);
    const store = transaction.objectStore(STORE_NAME);
    const request = callback(store);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => db.close();
  });
}

export async function saveWorkspaceHandle(handle: FileSystemDirectoryHandle) {
  await runTransaction('readwrite', (store) => store.put(handle, HANDLE_KEY));
}

export async function loadWorkspaceHandle() {
  return runTransaction<FileSystemDirectoryHandle | undefined>('readonly', (store) =>
    store.get(HANDLE_KEY),
  );
}

export async function clearWorkspaceHandle() {
  await runTransaction('readwrite', (store) => store.delete(HANDLE_KEY));
}

export async function queryWorkspacePermission(
  handle: FileSystemDirectoryHandle,
  request = false,
) {
  const options = { mode: 'readwrite' as const };
  if (request) {
    return handle.requestPermission(options);
  }
  return handle.queryPermission(options);
}

async function getDirectoryHandle(
  root: FileSystemDirectoryHandle,
  path: string[],
  create: boolean,
) {
  let current = root;
  for (const segment of path) {
    current = await current.getDirectoryHandle(segment, { create });
  }
  return current;
}

async function getFileHandle(
  root: FileSystemDirectoryHandle,
  path: string[],
  create: boolean,
) {
  const directory = await getDirectoryHandle(root, path.slice(0, -1), create);
  return directory.getFileHandle(path[path.length - 1], { create });
}

export async function ensureWorkspaceFolders(root: FileSystemDirectoryHandle) {
  await getDirectoryHandle(root, ['.poly-language'], true);
  await getDirectoryHandle(root, ['.poly-language', 'working'], true);
  await getDirectoryHandle(root, ['.poly-language', 'exports'], true);
  await getDirectoryHandle(root, ['.poly-language', 'locales'], true);
  await getDirectoryHandle(root, ['.poly-language', 'single-translation'], true);
}

export async function writeJsonFile(
  root: FileSystemDirectoryHandle,
  path: string[],
  data: unknown,
) {
  const fileHandle = await getFileHandle(root, path, true);
  const writable = await fileHandle.createWritable();
  await writable.write(JSON.stringify(data, null, 2));
  await writable.close();
}

export async function readJsonFile<T>(
  root: FileSystemDirectoryHandle,
  path: string[],
  fallback: T,
) {
  try {
    const fileHandle = await getFileHandle(root, path, false);
    const file = await fileHandle.getFile();
    const text = await file.text();
    if (!text.trim()) {
      return fallback;
    }
    return JSON.parse(text) as T;
  } catch {
    return fallback;
  }
}

export async function writeWorkspaceBundle(
  root: FileSystemDirectoryHandle,
  bundle: PersistedWorkspaceBundle,
) {
  await ensureWorkspaceFolders(root);
  await Promise.all([
    writeJsonFile(root, ['.poly-language', 'state.json'], bundle.workspaceState),
    writeJsonFile(root, ['.poly-language', 'history.json'], bundle.history),
    writeJsonFile(root, ['.poly-language', 'terms.json'], bundle.terms),
    writeJsonFile(root, ['.poly-language', 'accounts.json'], {
      activeAccountId: bundle.activeAccountId,
      items: bundle.accounts,
    }),
  ]);
}

async function collectFiles(
  directory: FileSystemDirectoryHandle,
  prefix: string,
): Promise<WorkspaceFile[]> {
  const files: WorkspaceFile[] = [];

  for await (const [name, handle] of directory.entries()) {
    const path = `${prefix}/${name}`;
    if (handle.kind === 'file') {
      const file = await (handle as FileSystemFileHandle).getFile();
      files.push({
        path,
        size: file.size,
        updatedAt: new Date(file.lastModified).toISOString(),
      });
      continue;
    }

    files.push(...(await collectFiles(handle as FileSystemDirectoryHandle, path)));
  }

  return files;
}

export async function listWorkspaceFiles(root: FileSystemDirectoryHandle) {
  try {
    const directory = await getDirectoryHandle(root, ['.poly-language'], false);
    const files = await collectFiles(directory, '.poly-language');
    return files.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  } catch {
    return [];
  }
}

async function collectLocaleJsonFiles(
  directory: FileSystemDirectoryHandle,
  prefix = '',
): Promise<Array<{ path: string; file: File }>> {
  const files: Array<{ path: string; file: File }> = [];

  for await (const [name, handle] of directory.entries()) {
    const nextPath = prefix ? `${prefix}/${name}` : name;
    if (handle.kind === 'directory') {
      files.push(
        ...(await collectLocaleJsonFiles(
          handle as FileSystemDirectoryHandle,
          nextPath,
        )),
      );
      continue;
    }

    if (!name.toLowerCase().endsWith('.json')) {
      continue;
    }

    const file = await (handle as FileSystemFileHandle).getFile();
    files.push({ path: nextPath, file });
  }

  return files;
}

export async function listLocaleFolders(root: FileSystemDirectoryHandle) {
  try {
    const localesRoot = await getDirectoryHandle(root, ['.poly-language', 'locales'], false);
    const locales: string[] = [];

    for await (const [name, handle] of localesRoot.entries()) {
      if (handle.kind === 'directory') {
        locales.push(name);
      }
    }

    return locales.sort((left, right) => left.localeCompare(right));
  } catch {
    return [];
  }
}

export async function ensureLocaleFolder(
  root: FileSystemDirectoryHandle,
  locale: string,
) {
  return getDirectoryHandle(root, ['.poly-language', 'locales', locale], true);
}

export async function listLocaleJsonFiles(
  root: FileSystemDirectoryHandle,
  locale: string,
) {
  try {
    const localeRoot = await getDirectoryHandle(
      root,
      ['.poly-language', 'locales', locale],
      false,
    );
    const files = await collectLocaleJsonFiles(localeRoot);
    return files.sort((left, right) => left.path.localeCompare(right.path));
  } catch {
    return [];
  }
}

export async function listJsonFilesAtPath(
  root: FileSystemDirectoryHandle,
  path: string[],
) {
  try {
    const directory = await getDirectoryHandle(root, path, false);
    const files = await collectLocaleJsonFiles(directory);
    return files.sort((left, right) => left.path.localeCompare(right.path));
  } catch {
    return [];
  }
}

export async function fileExists(
  root: FileSystemDirectoryHandle,
  path: string[],
) {
  try {
    await getFileHandle(root, path, false);
    return true;
  } catch {
    return false;
  }
}

export async function deleteFileAtPath(
  root: FileSystemDirectoryHandle,
  path: string[],
) {
  try {
    const directory = await getDirectoryHandle(root, path.slice(0, -1), false);
    await directory.removeEntry(path[path.length - 1]);
  } catch {
    // Ignore delete failures for missing files.
  }
}
