import type JSZipType from 'jszip';

export interface IInputFile {
  /** 원래 파일 이름 (zip 안이면 zip 안 경로 포함: "1학년4반/10415 홍길동.hwp") */
  path: string;
  /** 저장할 파일 이름 */
  name: string;
  data: ArrayBuffer;
  /** 어느 zip에서 나왔는지 */
  fromZip?: string;
}

/**
 * zip 안의 한글 파일명은 Windows 기본 압축 시 CP949(EUC-KR)로 저장되는 경우가 많다.
 * UTF-8로 올바르게 읽히면 UTF-8, 아니면 EUC-KR로 해석한다.
 */
export function decodeZipName(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder('euc-kr').decode(bytes);
    } catch {
      return new TextDecoder('utf-8').decode(bytes);
    }
  }
}

export async function loadJSZip(): Promise<typeof JSZipType> {
  const mod = await import(/* webpackChunkName: 'jszip' */ 'jszip');
  return (mod as unknown as { default: typeof JSZipType }).default || (mod as unknown as typeof JSZipType);
}

function baseName(p: string): string {
  const parts = p.split(/[/\\]/);
  return parts[parts.length - 1];
}

export function isJunk(p: string): boolean {
  const b = baseName(p);
  return /(^|[/\\])__MACOSX[/\\]/.test(p) || b === '.DS_Store' || b === 'Thumbs.db' || b.indexOf('~$') === 0 || b === '';
}

/** zip 안 zip을 몇 단계까지 풀지 */
const MAX_ZIP_DEPTH = 3;

/** zip을 풀어 파일 목록으로 만든다(zip 안의 zip도 몇 단계까지 푼다). 윈도 경로(\\)는 /로 바꾼다 */
export async function expandZip(zipName: string, data: ArrayBuffer, depth: number = 0): Promise<IInputFile[]> {
  const JSZip = await loadJSZip();
  const zip = await JSZip.loadAsync(data, {
    decodeFileName: (bytes: string[] | Uint8Array | Buffer) => decodeZipName(bytes as Uint8Array)
  });
  const out: IInputFile[] = [];
  const entries = Object.keys(zip.files).map((k) => zip.files[k]);
  for (const entry of entries) {
    if (entry.dir || isJunk(entry.name)) continue;
    const buf = await entry.async('arraybuffer');
    const path = entry.name.replace(/\\/g, '/').replace(/^\/+/, '');
    if (/\.zip$/i.test(path) && depth < MAX_ZIP_DEPTH) {
      let inner: IInputFile[];
      try {
        inner = await expandZip(path, buf, depth + 1);
      } catch {
        // 안쪽 zip이 깨졌으면 파일 그대로 둔다
        out.push({ path, name: baseName(path), data: buf, fromZip: zipName });
        continue;
      }
      inner.forEach((f) => out.push({ ...f, path: `${path.replace(/\.zip$/i, '')}/${f.path}`, fromZip: zipName }));
      continue;
    }
    out.push({ path, name: baseName(path), data: buf, fromZip: zipName });
  }
  return out;
}

/** 여러 파일을 하나의 zip으로 묶는다 (담임 다운로드용) */
export async function buildZip(files: { path: string; data: ArrayBuffer }[]): Promise<Blob> {
  const JSZip = await loadJSZip();
  const zip = new JSZip();
  files.forEach((f) => zip.file(f.path, f.data));
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
}
