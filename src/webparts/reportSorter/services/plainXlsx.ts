import { loadJSZip } from './zip';
import { dateText, isHiddenSheet, loadWorkbook, sheetToRows } from './excelSplit';

/**
 * 엑셀(.xlsx)을 값만 읽는 단순한 읽기.
 * ExcelJS(4.4.0)는 XML 이름 앞에 접두사가 붙은 엑셀(<x:workbook>처럼 엑셀 프로그램이 아닌 서버가 만든 파일)을 열지 못한다.
 * Forms가 내려 주는 퀴즈 엑셀이 열리지 않아(2026-12-25) 둔다. 접두사·절대 경로·빠진 칸 주소와 상관없이 표준의 낱말만 보고 읽는다.
 * 서식은 읽지 않으므로 값을 읽기만 하는 곳(설문·퀴즈 응답)에서만 쓴다. 원본을 고쳐 다시 저장하는 곳에는 쓰지 않는다.
 */

export interface IPlainSheet {
  name: string;
  rows: string[][];
}

const all = (n: Document | Element, name: string): Element[] => Array.prototype.slice.call(n.getElementsByTagNameNS('*', name));

function parseXml(text: string): Document {
  const doc = new DOMParser().parseFromString(text.replace(/^\uFEFF/, ''), 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('xml');
  return doc;
}

/** 관계 id 속성(r:id). 접두사가 무엇이든 이름공간 관계의 id */
const relIdOf = (el: Element): string => {
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === 'id' && a.prefix) return a.value;
  }
  return '';
};

/** 'xl/workbook.xml'에서 본 '../a.xml'·'/xl/a.xml'·'a.xml' → zip 안 경로 */
function resolve(from: string, target: string): string {
  if (target.charAt(0) === '/') return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  target.split('/').forEach((p) => {
    if (p === '..') parts.pop();
    else if (p && p !== '.') parts.push(p);
  });
  return parts.join('/');
}

const relsPath = (p: string): string => p.replace(/([^/]*)$/, '_rels/$1.rels');

/** 글자 칸: <t>를 이어 붙임(일본어 읽는 법 <rPh> 안의 것은 뺌) */
const textOf = (el: Element): string =>
  all(el, 't')
    .filter((t) => !(t.parentNode && (t.parentNode as Element).localName === 'rPh'))
    .map((t) => t.textContent || '')
    .join('');

/** 엑셀에 미리 정해진 날짜 서식 번호(한국어 엑셀 것 포함) */
const isDateId = (id: number): boolean => (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58);
const isDateCode = (code: string): boolean => /[ymdhs]/i.test(code.replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/general/gi, ''));

/** 'BC12' → 54(0부터). 주소가 없으면 -1 */
function colOf(ref: string | null): number {
  const m = /^([A-Z]+)/i.exec(ref || '');
  if (!m) return -1;
  let n = 0;
  for (const ch of m[1].toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}

/** 숨기지 않은 시트를 글자 2차원 배열로. xlsx가 아니거나 암호가 걸렸으면 오류 */
export async function readPlainXlsx(data: ArrayBuffer): Promise<IPlainSheet[]> {
  const JSZip = await loadJSZip();
  const zip = await JSZip.loadAsync(data);
  const names: { [lower: string]: string } = {};
  Object.keys(zip.files).forEach((n) => (names[n.replace(/\\/g, '/').toLowerCase()] = n));
  const read = async (path: string): Promise<Document | undefined> => {
    const f = names[path.toLowerCase()] && zip.file(names[path.toLowerCase()]);
    return f ? parseXml(await f.async('string')) : undefined;
  };
  const rels = async (path: string): Promise<{ id: string; type: string; path: string }[]> => {
    const doc = await read(relsPath(path));
    return doc ? all(doc, 'Relationship').map((r) => ({ id: r.getAttribute('Id') || '', type: r.getAttribute('Type') || '', path: resolve(path, r.getAttribute('Target') || '') })) : [];
  };
  const main = (await rels('')).filter((r) => /\/officeDocument$/.test(r.type))[0];
  const wbPath = main ? main.path : 'xl/workbook.xml';
  const wb = await read(wbPath);
  if (!wb) throw new Error('workbook');
  const parts = await rels(wbPath);
  const part = (kind: string): string => (parts.filter((r) => r.type.slice(-kind.length - 1) === `/${kind}`)[0] || { path: '' }).path;

  const strings = part('sharedStrings') && (await read(part('sharedStrings')));
  const shared = strings ? all(strings, 'si').map(textOf) : [];
  const styles = part('styles') && (await read(part('styles')));
  const dateStyles: boolean[] = [];
  if (styles) {
    const codes: { [id: string]: string } = {};
    all(styles, 'numFmt').forEach((f) => (codes[f.getAttribute('numFmtId') || ''] = f.getAttribute('formatCode') || ''));
    const xfs = all(styles, 'cellXfs')[0];
    if (xfs)
      all(xfs, 'xf').forEach((x) => {
        const id = x.getAttribute('numFmtId') || '0';
        dateStyles.push(codes[id] !== undefined ? isDateCode(codes[id]) : isDateId(Number(id)));
      });
  }
  const pr = all(wb, 'workbookPr')[0];
  const shift = pr && /^(1|true)$/.test(pr.getAttribute('date1904') || '') ? 1462 : 0;

  const valueOf = (c: Element): string => {
    const t = c.getAttribute('t') || 'n';
    if (t === 'inlineStr') return all(c, 'is').map(textOf).join('');
    const v = all(c, 'v')[0];
    const raw = v ? v.textContent || '' : '';
    if (raw === '') return '';
    if (t === 's') return shared[Number(raw)] || '';
    if (t === 'b') return raw === '1' ? 'true' : 'false';
    if (t === 'd') {
      const d = new Date(/[zZ]|[+-]\d\d:\d\d$/.test(raw) ? raw : `${raw}${raw.indexOf('T') > 0 ? 'Z' : ''}`);
      return isNaN(d.getTime()) ? raw : dateText(d);
    }
    if (t !== 'n') return raw;
    const n = Number(raw);
    if (isNaN(n)) return raw;
    return dateStyles[Number(c.getAttribute('s') || '0')] ? dateText(new Date(Math.round((n + shift - 25569) * 86400) * 1000)) : String(n);
  };

  const out: IPlainSheet[] = [];
  for (const s of all(wb, 'sheet')) {
    if (/hidden/i.test(s.getAttribute('state') || '')) continue;
    const rel = parts.filter((r) => r.id === relIdOf(s))[0];
    const doc = rel && /\/worksheet$/.test(rel.type) ? await read(rel.path) : undefined;
    if (!doc) continue;
    const rows: string[][] = [];
    let width = 0;
    all(doc, 'row').forEach((r) => {
      const at = Number(r.getAttribute('r')) || rows.length + 1;
      while (rows.length < at) rows.push([]);
      const line = rows[at - 1];
      all(r, 'c').forEach((c) => {
        const k = colOf(c.getAttribute('r'));
        const col = k >= 0 ? k : line.length;
        while (line.length <= col) line.push('');
        line[col] = valueOf(c).trim();
      });
      width = Math.max(width, line.length);
    });
    rows.forEach((line) => {
      while (line.length < width) line.push('');
    });
    out.push({ name: s.getAttribute('name') || '', rows });
  }
  if (!out.length) throw new Error('sheets');
  return out;
}

/** 숨기지 않은 시트의 글자. 보통 읽기로 열리지 않으면 값만 읽는 방법으로 한 번 더(둘 다 안 되면 처음 오류) */
export async function readSheets(fileName: string, data: ArrayBuffer): Promise<IPlainSheet[]> {
  try {
    const wb = await loadWorkbook(fileName, data);
    const list = wb.worksheets.filter((w) => !isHiddenSheet(w)).map((w) => ({ name: w.name, rows: sheetToRows(w) }));
    // 오류 없이 빈 문서로 읽히는 파일도 있어 한 번 더 본다
    if (list.some((s) => s.rows.length > 0)) return list;
    return await readPlainXlsx(data).catch(() => list);
  } catch (e) {
    try {
      return await readPlainXlsx(data);
    } catch {
      throw e;
    }
  }
}
