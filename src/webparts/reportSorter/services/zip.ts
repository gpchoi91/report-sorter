import type JSZipType from 'jszip';

export interface IInputFile {
  /** 원래 파일 이름 (zip 안이면 zip 안 경로 포함: "1학년4반/10415 홍길동.hwp") */
  path: string;
  /** 저장할 파일 이름 */
  name: string;
  data: ArrayBuffer;
  /** 어느 zip에서 나왔는지 */
  fromZip?: string;
  /** zip에 적힌 그 파일의 고친 시각(차례를 견줄 때만 쓴다) */
  at?: number;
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

/** 한 번에 풀 수 있는 파일 수·전체 크기(U-5: 큰 zip이나 압축 폭탄으로 탭이 멈추지 않게) */
export const ZIP_MAX_FILES = 3000;
export const ZIP_MAX_BYTES = 1024 * 1024 * 1024;

/** 풀 수 있는 한도를 넘음 */
export class ZipLimitError extends Error {
  public readonly zipLimit = true;
  public constructor(message: string) {
    super(message);
    // ES5로 빌드하면 Error를 이어받은 클래스의 instanceof가 깨지므로 원형을 다시 잇는다
    Object.setPrototypeOf(this, ZipLimitError.prototype);
  }
}

/** 한도를 넘어 풀지 않은 zip인가(ZipLimitError) */
export const isZipLimit = (e: unknown): e is ZipLimitError => !!e && (e as { zipLimit?: boolean }).zipLimit === true;

interface IZipBudget {
  files: number;
  bytes: number;
}

const mb = (n: number): string => `${Math.round(n / (1024 * 1024))}MB`;

function spend(b: IZipBudget, zipName: string, files: number, bytes: number): void {
  b.files += files;
  b.bytes += bytes;
  if (b.files > ZIP_MAX_FILES) throw new ZipLimitError(`${zipName}: 압축 안 파일이 ${ZIP_MAX_FILES}개보다 많아 풀지 않았습니다. 나눠서 압축해 올려 주세요.`);
  if (b.bytes > ZIP_MAX_BYTES) throw new ZipLimitError(`${zipName}: 압축을 풀면 ${mb(ZIP_MAX_BYTES)}보다 커서 풀지 않았습니다. 나눠서 압축해 올려 주세요.`);
}

/** JSZip이 읽은 항목의 풀린 크기(모르면 0) */
function declaredSize(entry: unknown): number {
  const d = (entry as { _data?: { uncompressedSize?: number } })._data;
  const n = d && Number(d.uncompressedSize);
  return n && isFinite(n) && n > 0 ? n : 0;
}

/** zip은 시각을 시간대 없이 적는데 JSZip이 UTC로 읽는다: 이 컴퓨터 시각으로 되돌린다 */
const localTime = (d: Date): number => new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds()).getTime();

/**
 * zip을 풀어 파일 목록으로 만든다(zip 안의 zip도 몇 단계까지 푼다). 윈도 경로(\\)는 /로 바꾼다.
 * 파일 수·풀린 크기가 한도를 넘으면 ZipLimitError(풀기 전에 zip이 적어 둔 크기로 먼저 막고, 실제로 푼 크기로 한 번 더 막는다)
 */
export async function expandZip(zipName: string, data: ArrayBuffer, depth: number = 0, budget: IZipBudget = { files: 0, bytes: 0 }): Promise<IInputFile[]> {
  const JSZip = await loadJSZip();
  const zip = await JSZip.loadAsync(data, {
    decodeFileName: (bytes: string[] | Uint8Array | Buffer) => decodeZipName(bytes as Uint8Array)
  });
  const out: IInputFile[] = [];
  const entries = Object.keys(zip.files)
    .map((k) => zip.files[k])
    .filter((e) => !e.dir && !isJunk(e.name));
  // 풀기 전에: zip이 적어 둔 항목 수·크기
  const declared = entries.reduce((n, e) => n + declaredSize(e), 0);
  if (budget.files + entries.length > ZIP_MAX_FILES || budget.bytes + declared > ZIP_MAX_BYTES) spend({ ...budget }, zipName, entries.length, declared);
  for (const entry of entries) {
    const buf = await entry.async('arraybuffer');
    const path = entry.name.replace(/\\/g, '/').replace(/^\/+/, '');
    if (/\.zip$/i.test(path) && depth < MAX_ZIP_DEPTH) {
      let inner: IInputFile[];
      try {
        inner = await expandZip(path, buf, depth + 1, budget);
      } catch (e) {
        if (isZipLimit(e)) throw e;
        // 안쪽 zip이 깨졌으면 파일 그대로 둔다
        spend(budget, zipName, 1, buf.byteLength);
        out.push({ path, name: baseName(path), data: buf, fromZip: zipName });
        continue;
      }
      inner.forEach((f) => out.push({ ...f, path: `${path.replace(/\.zip$/i, '')}/${f.path}`, fromZip: zipName }));
      continue;
    }
    spend(budget, zipName, 1, buf.byteLength);
    out.push({ path, name: baseName(path), data: buf, fromZip: zipName, ...(entry.date ? { at: localTime(entry.date) } : {}) });
  }
  return out;
}

/** 같은 경로가 두 번이면 뒤의 것에 ' (2)'를 붙인다(U-22: zip에 넣을 때 앞 파일이 말없이 덮이지 않게, 대소문자 무시) */
export function uniqueZipPaths<T extends { path: string }>(files: T[]): T[] {
  const used: { [k: string]: boolean } = {};
  return files.map((f) => {
    let p = f.path;
    const m = /^(.*?)(\.[^./]+)?$/.exec(f.path) || [f.path, f.path, ''];
    for (let i = 2; used[p.toLowerCase()]; i++) p = `${m[1]} (${i})${m[2] || ''}`;
    used[p.toLowerCase()] = true;
    return p === f.path ? f : { ...f, path: p };
  });
}

/** 여러 파일을 하나의 zip으로 묶는다 (담임 다운로드용). 같은 경로는 번호를 붙여 모두 넣는다 */
export async function buildZip(files: { path: string; data: ArrayBuffer }[]): Promise<Blob> {
  const JSZip = await loadJSZip();
  const zip = new JSZip();
  uniqueZipPaths(files).forEach((f) => zip.file(f.path, f.data));
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
}
