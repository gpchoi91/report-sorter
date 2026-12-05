/** 폴더를 통째로 올릴 때 쓰는 도우미. 파일마다 폴더 안 경로(relPath)를 붙여 둔다 */

export type PickedFile = File & { relPath?: string };

export function pathOf(f: File): string {
  const p = (f as PickedFile).relPath || (f as File & { webkitRelativePath?: string }).webkitRelativePath;
  return p || f.name;
}

function withPath(f: File, path: string): PickedFile {
  try {
    Object.defineProperty(f, 'relPath', { value: path, configurable: true });
  } catch {
    /* 무시 */
  }
  return f as PickedFile;
}

interface IEntry {
  isFile: boolean;
  isDirectory: boolean;
  name: string;
  fullPath: string;
  file?: (ok: (f: File) => void, fail: (e: unknown) => void) => void;
  createReader?: () => { readEntries: (ok: (e: IEntry[]) => void, fail: (e: unknown) => void) => void };
}

async function walk(entry: IEntry, out: PickedFile[]): Promise<void> {
  if (entry.isFile && entry.file) {
    const f = await new Promise<File>((resolve, reject) => entry.file!(resolve, reject));
    out.push(withPath(f, entry.fullPath.replace(/^\//, '')));
    return;
  }
  if (entry.isDirectory && entry.createReader) {
    const reader = entry.createReader();
    // readEntries는 한 번에 100개 정도만 주므로 빌 때까지 반복
    for (;;) {
      const batch = await new Promise<IEntry[]>((resolve, reject) => reader.readEntries(resolve, reject));
      if (!batch.length) break;
      for (const e of batch) await walk(e, out);
    }
  }
}

/** 끌어 놓은 항목(파일·폴더 섞여도 됨)을 파일 목록으로 펼친다 */
export async function filesFromDrop(dt: DataTransfer): Promise<PickedFile[]> {
  const items = dt.items ? Array.from(dt.items) : [];
  const entries = items
    .map((i) => (i.kind === 'file' && i.webkitGetAsEntry ? (i.webkitGetAsEntry() as unknown as IEntry | null) : null))
    .filter((e): e is IEntry => !!e);
  if (!entries.length) return Array.from(dt.files);
  const out: PickedFile[] = [];
  for (const e of entries) await walk(e, out);
  return out;
}

/** 폴더 고르기 창에서 받은 파일 */
export function filesFromInput(list: FileList): PickedFile[] {
  return Array.from(list).map((f) => withPath(f, pathOf(f)));
}
