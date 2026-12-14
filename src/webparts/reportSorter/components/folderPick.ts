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

async function walk(entry: IEntry, out: PickedFile[], failed: string[]): Promise<void> {
  const where = entry.fullPath.replace(/^\//, '') || entry.name;
  if (entry.isFile && entry.file) {
    try {
      const f = await new Promise<File>((resolve, reject) => entry.file!(resolve, reject));
      out.push(withPath(f, where));
    } catch {
      failed.push(where);
    }
    return;
  }
  if (entry.isDirectory && entry.createReader) {
    const reader = entry.createReader();
    // readEntries는 한 번에 100개 정도만 주므로 빌 때까지 반복. 한 폴더를 못 읽으면 그 폴더만 건너뛴다(U-16)
    for (;;) {
      let batch: IEntry[];
      try {
        batch = await new Promise<IEntry[]>((resolve, reject) => reader.readEntries(resolve, reject));
      } catch {
        failed.push(`${where}/`);
        break;
      }
      if (!batch.length) break;
      for (const e of batch) await walk(e, out, failed);
    }
  }
}

/**
 * 끌어 놓은 항목(파일·폴더 섞여도 됨)을 파일 목록으로 펼친다.
 * failed: 읽지 못해 뺀 파일·폴더 경로(폴더는 끝에 /)를 여기에 더한다(U-16: 말없이 빠지지 않게)
 */
export async function filesFromDrop(dt: DataTransfer, failed: string[] = []): Promise<PickedFile[]> {
  const items = dt.items ? Array.from(dt.items).filter((i) => i.kind === 'file') : [];
  if (!items.length) return Array.from(dt.files);
  const out: PickedFile[] = [];
  // 항목을 먼저 모두 꺼낸다(await 뒤에는 DataTransfer가 비므로). 폴더 항목을 못 얻은 것은 파일로 받는다
  const parts = items.map((i) => {
    const e = i.webkitGetAsEntry ? (i.webkitGetAsEntry() as unknown as IEntry | null) : null;
    return { e, f: e ? null : i.getAsFile() };
  });
  for (const p of parts) {
    if (p.e) await walk(p.e, out, failed);
    else if (p.f) out.push(withPath(p.f, p.f.name));
    else failed.push('(이름 모름)');
  }
  return out;
}

/** 폴더 고르기 창에서 받은 파일 */
export function filesFromInput(list: FileList): PickedFile[] {
  return Array.from(list).map((f) => withPath(f, pathOf(f)));
}
