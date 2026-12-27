import { Graph, friendlyError, isStatus } from './graph';
import { chatFailText, mayHaveArrived } from './limits';
import { IStoreLocation, StoreConflictError, isStoreConflict, readJsonTagged, writeJsonIf } from './store';
import { IHomeroom, classKey, sanitizeName, shortName, toClassCode, yearFolderName } from './classify';
import { classFolderPath } from './classFolder';
import { IHomonymLink, homonymEmail, knownMailOf } from './names';
import { envName } from './env';
import { loadExcelJS } from './excelSplit';
import { NOTIFY_HOMONYM_MSG, NOTIFY_NO_HOMEROOM_MSG, fitPath, uploadOnce } from './processor';
import { pool } from './pool';
import { isoDate } from './dates';
import {
  IClassVol,
  IVol,
  IVolCert,
  ITellTarget,
  TellKind,
  byDate,
  clsLabel,
  clsOf,
  endOf,
  fillVol,
  hoursOf,
  neisDate,
  numOf,
  toldAfter,
  validVol,
  volChatHtml,
  volsOfClass
} from './volunteer';

/**
 * 봉사활동 기록 저장(사용자 요청 2026-12-24).
 *  - 앱 설정 폴더 '봉사활동/2026학년도/학교 활동.json': 담당 선생님들이 올린 활동 모두
 *  - 앱 설정 폴더 '봉사활동/2026학년도/1-4.json': 그 반 담임이 올린 우리 반 활동·학생 한 명 봉사와 '나이스에 넣음' 표시
 *  - 문서 '19. 봉사활동/2026학년도/00. 확인서 원본/{활동 이름}/파일', '…/104(담임)/104 봉사활동 기록.xlsx'
 * 여럿이 함께 고치는 파일이라 판(eTag)을 보고 쓰고, 겹치면 다시 읽어 얹는다.
 */
export const VOL_DIR = '봉사활동';
export const VOL_ROOT_NAME = '19. 봉사활동';
export const volRoot = (): string => envName(VOL_ROOT_NAME);
export const CERT_FOLDER = '00. 확인서 원본';
const schoolRel = (year: number): string => `${VOL_DIR}/${yearFolderName(year)}/학교 활동.json`;
const classRel = (year: number, cls: string): string => `${VOL_DIR}/${yearFolderName(year)}/${cls}.json`;

/** 활동을 고칠 수 있는가: 올린 분·관리자, 우리 반 활동은 그 반 담임 */
export function canEditVol(v: IVol, me: { emails: string[]; admin: boolean; classes: string[] }): boolean {
  if (me.admin) return true;
  if (v.own) return me.classes.indexOf(v.own) >= 0;
  return !!v.by.email && me.emails.indexOf(v.by.email) >= 0;
}

/** 내가 연 뒤 다른 분(또는 다른 창)이 그 활동을 고치거나 지웠다 */
export class VolChangedError extends Error {
  constructor(gone: boolean) {
    super(gone ? '그사이 이 활동이 지워졌습니다. 화면을 다시 불러와 주세요.' : '그사이 이 활동 내용이 바뀌었습니다. 화면을 다시 불러온 뒤 고쳐 주세요. 지금 적은 내용은 저장하지 않았습니다.');
    Object.setPrototypeOf(this, VolChangedError.prototype);
    this.name = 'VolChangedError';
  }
}

/** 선생님이 고치는 내용만(알림 기록·확인서 링크는 뺌) */
const bodyOf = (v: IVol): string => {
  const { told, certs, edited, ...rest } = v;
  const r = rest as unknown as Record<string, unknown>;
  // 화면에 남은 빈 값(undefined)은 파일에는 없으니 견주지 않는다
  return JSON.stringify([told ? 0 : 0, certs ? 0 : 0, edited ? 0 : 0, Object.keys(r).sort().filter((k) => r[k] !== undefined).map((k) => [k, r[k]])]);
};
/** 내용만(누를 때마다 새로 적히는 시각은 뺌): 저장은 됐는데 응답만 끊긴 뒤 다시 누른 저장을 알아본다 */
const coreOf = (v: IVol): string => bodyOf({ ...v, at: '', ...(v.fixedAt ? { fixedAt: 'o' } : {}) });

const mergeCerts = (a: IVolCert[] = [], b: IVolCert[] = []): IVolCert[] => a.concat(b.filter((x) => !a.some((y) => y.url === x.url)));

/** 알린 기록: 파일 것이 먼저, 채팅은 갔지만 파일에 못 적은 것은 화면 것으로 채운다 */
function mergeTold(cur: IVol['told'], mine: IVol['told']): IVol['told'] {
  if (!cur || !mine) return cur || mine;
  const out: NonNullable<IVol['told']> = { ...cur };
  Object.keys(mine).forEach((c) => (out[c] = { ...mine[c], ...(cur[c] || {}) }));
  return out;
}

/** 활동 하나를 목록에 넣거나 바꾼다. base = 화면이 연 때의 활동(새 활동이면 없음) */
export function upsertVol(list: IVol[], vol: IVol, base?: IVol): IVol[] {
  const i = list.map((x) => x.id).indexOf(vol.id);
  if (i < 0) {
    if (base) throw new VolChangedError(true);
    return list.concat([vol]);
  }
  const cur = list[i];
  const out = list.slice();
  const certs = mergeCerts(cur.certs, vol.certs);
  // 응답이 끊겨 다시 보낸 저장이면 이미 들어가 있다
  if (coreOf(cur) === coreOf(vol)) {
    out[i] = { ...cur, ...(certs.length ? { certs } : {}) };
    return out;
  }
  if (base && bodyOf(cur) !== bodyOf(base)) throw new VolChangedError(false);
  const told = mergeTold(cur.told, vol.told);
  out[i] = { ...vol, ...(told ? { told } : {}), ...(certs.length ? { certs } : {}) };
  return out;
}

function readList(x: unknown): IVol[] {
  return Array.isArray(x) ? x.filter(validVol).map(fillVol) : [];
}
interface ISchoolFile {
  vols: IVol[];
}

export interface ITellResult {
  cls: string;
  kind: TellKind;
  state: 'sent' | 'self' | 'fail';
  why?: string;
  /** 응답이 끊겨 이미 갔을 수 있음 */
  maybe?: boolean;
}

export interface ITellOptions {
  homerooms: IHomeroom[];
  me: { id: string; displayName: string; mail?: string; userPrincipalName: string };
  myClasses: { grade: number; cls: number }[];
  homonyms: string[];
  links: IHomonymLink[];
  appLink?: string;
  note?: string;
  onStatus?: (s: string) => void;
}

/** 엑셀이 열려 있어 바꾸지 못함 */
const LOCKED = '엑셀 파일이 열려 있어 바꾸지 못했습니다. 닫은 뒤 다시 저장하면 바뀝니다';

export class VolunteerStore {
  /** 응답이 끊겨 담임이 이미 받았을 수 있는 안내('활동|반|종류'). 다시 알리기 전에 묻는다(R3G-1) */
  private cut: { [key: string]: boolean } = {};

  constructor(private graph: Graph, private loc: IStoreLocation, private driveId: string, public readonly year: number) {}

  /** 이번에 알릴 반 가운데 지난번에 이미 받았을 수 있는 반 */
  public maybeTold(volId: string, targets: { cls: string; kind: TellKind }[]): string[] {
    return targets.filter((t) => this.cut[`${volId}|${t.cls}|${t.kind}`]).map((t) => t.cls);
  }

  private async read<T>(rel: string, shape: (x: unknown) => T, empty: T): Promise<{ value: T; tag: Awaited<ReturnType<typeof readJsonTagged>>['tag'] }> {
    const r = await readJsonTagged<unknown>(this.graph, this.loc, rel);
    if (!r.tag) return { value: empty, tag: undefined };
    // 파일은 있는데 내용이 비었거나 모양이 다르면(올리는 중 끊김 등) 덮어쓰지 않게 멈춘다
    if (!r.value || typeof r.value !== 'object') throw new Error(`봉사활동 기록 파일('${rel}')이 비어 있어 멈췄습니다. 관리자에게 알려 주세요(SharePoint 버전 기록으로 되살릴 수 있습니다).`);
    return { value: shape(r.value), tag: r.tag };
  }

  private async change<T>(rel: string, shape: (x: unknown) => T, empty: T, fn: (cur: T) => T | undefined): Promise<T> {
    for (let n = 0; ; n++) {
      const cur = await this.read(rel, shape, empty);
      const next = fn(cur.value);
      if (next === undefined) return cur.value;
      try {
        await writeJsonIf(this.graph, this.loc, rel, next, cur.tag);
        return next;
      } catch (e) {
        if (!isStoreConflict(e)) throw e;
        if (n >= 5) throw new StoreConflictError(rel);
        await new Promise((resolve) => setTimeout(resolve, 60 * (n + 1) + Math.random() * 120));
      }
    }
  }

  private static schoolShape(x: unknown): ISchoolFile {
    return { vols: readList((x as ISchoolFile).vols) };
  }
  private static classShape(x: unknown): IClassVol {
    const c = x as IClassVol;
    return { acts: readList(c.acts), put: c.put && typeof c.put === 'object' ? c.put : {}, ...(c.ok && typeof c.ok === 'object' ? { ok: c.ok } : {}), ...(c.apart && typeof c.apart === 'object' ? { apart: c.apart } : {}) };
  }

  /** 학교 활동 모두 */
  public async school(): Promise<IVol[]> {
    return (await this.read(schoolRel(this.year), VolunteerStore.schoolShape, { vols: [] })).value.vols;
  }

  /** 한 반: 우리 반 활동과 넣음 표시 */
  public async cls(cls: string): Promise<IClassVol> {
    return (await this.read(classRel(this.year, cls), VolunteerStore.classShape, { acts: [], put: {} })).value;
  }

  /** 여러 반 파일(넣음 현황용) */
  public async classes(list: string[]): Promise<{ [cls: string]: IClassVol }> {
    const out: { [cls: string]: IClassVol } = {};
    await pool(list, 5, async (c) => {
      out[c] = await this.cls(c);
    });
    return out;
  }

  public changeSchool(fn: (vols: IVol[]) => IVol[] | undefined): Promise<IVol[]> {
    return this.change(schoolRel(this.year), VolunteerStore.schoolShape, { vols: [] }, (c) => {
      const vols = fn(c.vols);
      return vols && { vols };
    }).then((r) => r.vols);
  }

  public changeClass(cls: string, fn: (c: IClassVol) => IClassVol | undefined): Promise<IClassVol> {
    return this.change(classRel(this.year, cls), VolunteerStore.classShape, { acts: [], put: {} }, fn);
  }

  /** 활동 저장(새로 또는 고치기). 저장된 활동을 돌려준다 */
  public async save(vol: IVol, base?: IVol): Promise<IVol> {
    // 파일에 적힌 모양 그대로(빈 값 없이) 돌려줘야 다음 저장 때 '그사이 바뀜'으로 잘못 보지 않는다
    const find = (l: IVol[]): IVol => JSON.parse(JSON.stringify(l.filter((v) => v.id === vol.id)[0])) as IVol;
    if (vol.own) return find((await this.changeClass(vol.own, (c) => ({ ...c, acts: upsertVol(c.acts, vol, base) }))).acts);
    return find(await this.changeSchool((l) => upsertVol(l, vol, base)));
  }

  /** 활동 지우기(나이스에 넣은 표시는 남겨 담임이 '나이스에서 지워 주세요'를 보게 한다) */
  public async remove(vol: IVol): Promise<void> {
    const cut = (l: IVol[]): IVol[] | undefined => (l.some((v) => v.id === vol.id) ? l.filter((v) => v.id !== vol.id) : undefined);
    if (vol.own) {
      await this.changeClass(vol.own, (c) => {
        const acts = cut(c.acts);
        return acts && { ...c, acts };
      });
    } else await this.changeSchool(cut);
  }

  /** 확인서 원본 보관. 학교 활동은 '00. 확인서 원본/{활동 이름}', 우리 반 활동은 반 폴더의 '확인서/{활동 이름}' */
  public async uploadCert(vol: IVol, file: File, homerooms: IHomeroom[]): Promise<IVolCert> {
    const base = vol.own ? `${await this.classFolder(vol.own, homerooms)}/확인서` : `${volRoot()}/${yearFolderName(this.year)}/${CERT_FOLDER}`;
    const folder = `${base}/${sanitizeName(vol.name, 80) || '활동'}`;
    const r = await uploadOnce(this.graph, this.driveId, fitPath(folder, sanitizeName(file.name) || '확인서'), await file.arrayBuffer());
    return { name: r.item.name, url: r.item.webUrl, at: new Date().toISOString() };
  }

  private async classFolder(cls: string, homerooms: IHomeroom[]): Promise<string> {
    const [grade, c] = cls.split('-').map(Number);
    const hr = homerooms.filter((h) => h.grade === grade && h.cls === c)[0];
    if (!hr) return `${volRoot()}/${yearFolderName(this.year)}/${toClassCode(grade, c)}`;
    return classFolderPath(this.graph, this.driveId, volRoot(), this.year, hr);
  }

  /** 반 폴더의 '104 봉사활동 기록.xlsx'를 확정된 활동으로 통째로 다시 만든다 */
  public async writeClassBook(cls: string, homerooms: IHomeroom[], school?: IVol[], cv?: IClassVol): Promise<string> {
    const own = cv || (await this.cls(cls));
    const data = await classBook(volsOfClass(school || (await this.school()), own, cls), cls, this.year, own.put);
    const [grade, c] = cls.split('-').map(Number);
    const path = `${await this.classFolder(cls, homerooms)}/${toClassCode(grade, c)} 봉사활동 기록.xlsx`;
    try {
      return (await this.graph.upload(this.driveId, path, data, 'replace')).webUrl;
    } catch (e) {
      if (isStatus(e, 423)) throw new Error(LOCKED);
      throw e;
    }
  }

  private booking: { [cls: string]: Promise<unknown> } = {};
  /** '넣었어요' 뒤에 반 기록 엑셀을 뒤에서 고친다. 이어 눌러도 순서대로(늦은 쓰기가 옛 내용으로 덮지 않게). 못 하면 다음 저장 때 다시 */
  public refreshBook(cls: string, homerooms: IHomeroom[], cv: IClassVol): void {
    this.booking[cls] = (this.booking[cls] || Promise.resolve()).then(async () => this.writeClassBook(cls, homerooms, await this.school(), cv)).catch(() => undefined);
  }

  /** 여러 반의 기록 엑셀. now = 방금 저장한 활동(바로 다시 읽으면 옛 값이 나올 수 있어 얹는다), cut = 방금 지운 활동 id. 실패한 반과 까닭 */
  public async writeClassBooks(list: string[], homerooms: IHomeroom[], now?: IVol, cut?: string): Promise<{ cls: string; why: string }[]> {
    const bad: { cls: string; why: string }[] = [];
    if (!list.length) return bad;
    const fresh = (l: IVol[], mine: boolean): IVol[] => {
      const rest = l.filter((v) => v.id !== (now ? now.id : cut) && v.id !== cut);
      return now && mine ? rest.concat([now]) : rest;
    };
    const school = fresh(await this.school(), !!now && !now.own);
    await pool(list, 3, async (cls) => {
      try {
        const cv = await this.cls(cls);
        await this.writeClassBook(cls, homerooms, school, { ...cv, acts: fresh(cv.acts, !!now && now.own === cls) });
      } catch (e) {
        bad.push({ cls, why: friendlyError(e) });
      }
    });
    return bad;
  }

  /**
   * 담임께 반마다 한 통씩 알리고, 보낸 반을 활동에 적어 둔다(다시 눌러도 같은 안내가 또 가지 않게).
   * 돌려주는 vol에는 보낸 기록이 들어 있다(기록 파일에 적지 못했어도 화면에서는 다시 보내라고 하지 않게). unsaved = 보냈지만 기록 파일에 적지 못한 반
   */
  public async tell(vol: IVol, targets: ITellTarget[], o: ITellOptions): Promise<{ list: ITellResult[]; vol: IVol; unsaved: string[] }> {
    const out: ITellResult[] = [];
    let wait: { cls: string; to: { first?: string; fixed?: string } }[] = [];
    let now = vol;
    const flush = async (): Promise<void> => {
      if (!wait.length) return;
      const list = wait.slice();
      await this.changeSchool((vols) => {
        if (!vols.some((v) => v.id === vol.id)) return undefined;
        return vols.map((v) => {
          if (v.id !== vol.id) return v;
          const told = { ...(v.told || {}) };
          // 보낸 내용(vol)의 표를 적는다: 그사이 또 바뀌었으면 다시 알릴 반으로 남는다
          list.forEach((x) => (told[x.cls] = { ...(told[x.cls] || {}), ...x.to }));
          return { ...v, told };
        });
      });
      // 적은 뒤에만 비운다(실패하면 다음 번에 함께 다시 적는다)
      wait = wait.filter((x) => list.indexOf(x) < 0);
    };
    for (let i = 0; i < targets.length; i++) {
      const t = targets[i];
      if (o.onStatus) o.onStatus(`담임 선생님께 알리는 중... ${i + 1}/${targets.length}`);
      const r = await this.tellOne(vol, t, o);
      out.push(r);
      const cutKey = `${vol.id}|${t.cls}|${t.kind}`;
      if (r.maybe) this.cut[cutKey] = true;
      else if (r.state !== 'fail') delete this.cut[cutKey];
      if (r.state !== 'fail') {
        const to = toldAfter(now, t.cls, t.kind, new Date().toISOString());
        now = { ...now, told: { ...(now.told || {}), [t.cls]: to } };
        wait.push({ cls: t.cls, to });
      }
      if (wait.length >= 5) await flush().catch(() => undefined);
    }
    await flush().catch(() => undefined);
    // 한 번 더(잠깐 끊긴 것이면 이때 적힌다)
    if (wait.length) await flush().catch(() => undefined);
    return { list: out, vol: now, unsaved: wait.map((x) => x.cls) };
  }

  private async tellOne(vol: IVol, t: ITellTarget, o: ITellOptions): Promise<ITellResult> {
    const [grade, c] = t.cls.split('-').map(Number);
    const hr = o.homerooms.filter((h) => h.grade === grade && h.cls === c)[0];
    const { cls, kind } = t;
    if (!hr) return { cls, kind, state: 'fail', why: `${NOTIFY_NO_HOMEROOM_MSG.replace(/^알림 실패: /, '')}. 관리자에게 담임 명단에 넣어 달라고 하세요` };
    const mine = [o.me.mail, o.me.userPrincipalName].map((x) => (x || '').toLowerCase()).filter((x) => x);
    if (o.myClasses.some((h) => h.grade === grade && h.cls === c)) return { cls, kind, state: 'self' };
    let mail = (hr.teacherEmail || '').trim() || undefined;
    if (!mail) {
      const look = homonymEmail(hr.teacherName, o.homonyms, o.homerooms, o.links);
      if (look.kind === 'unknown') return { cls, kind, state: 'fail', why: NOTIFY_HOMONYM_MSG };
      mail = look.kind === 'email' ? look.email : knownMailOf(hr.teacherName, o.homerooms, o.links);
    }
    if (mail && mine.indexOf(mail.toLowerCase()) >= 0) return { cls, kind, state: 'self' };
    let posting = false;
    try {
      const user = await this.graph.findUser(mail, hr.teacherEmail || !mail ? hr.teacherName : undefined);
      if (!user) throw new Error('담임 선생님 계정을 찾지 못했습니다');
      posting = true;
      await this.graph.sendOneOnOne(
        o.me.id,
        user.id,
        volChatHtml({ vol, cls: t.cls, kind: t.kind, who: vol.by.name || shortName(o.me.displayName), year: this.year, appLink: o.appLink, note: o.note, rest: t.rest })
      );
      return { cls, kind, state: 'sent' };
    } catch (e) {
      return { cls, kind, state: 'fail', why: posting ? chatFailText(e) : friendlyError(e), ...(posting && mayHaveArrived(e) ? { maybe: true } : {}) };
    }
  }
}

export const BOOK_HEAD = ['학번', '번호', '이름', '활동 이름', '시작일자', '종료일자', '시간', '학교/개인 구분', '장소 또는 주관기관명', '봉사활동내용', '영역구분', '담당', '확인서', '나이스에 넣은 날'];

/** 엑셀 수식으로 읽히지 않게 */
const safe = (t: string): string => (/^[=+\-@]/.test(t) ? `'${t}` : t);

/** 반 기록 엑셀 줄(확정된 활동만, 번호순 → 날짜순). 확인서는 따로 링크로 */
export function classBookRows(vols: IVol[], cls: string, put: IClassVol['put']): { cells: (string | number)[]; url?: string }[] {
  const rows: { id: string; k: string; cells: (string | number)[]; url?: string }[] = [];
  vols
    .filter((v) => v.fixedAt)
    .sort(byDate)
    .forEach((v) => {
      const cert = (v.certs || [])[(v.certs || []).length - 1];
      v.students
        .filter((s) => clsOf(s.id) === cls)
        .forEach((s) => {
          const m = (put[v.id] || {})[s.id];
          rows.push({
            id: s.id,
            k: v.from,
            url: cert && /^https:\/\//.test(cert.url) ? cert.url : undefined,
            cells: [s.id, numOf(s.id), safe(s.name), safe(v.name), neisDate(v.from), neisDate(endOf(v)), hoursOf(v, s) || '', v.kind, safe(v.place), safe(v.what), v.area, safe(v.by.name), cert ? '확인서 열기' : '', m ? `${isoDate(new Date(m.at))}${m.x ? ' 엑셀로 확인' : ''}` : '']
          });
        });
    });
  return rows.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : a.k < b.k ? -1 : a.k > b.k ? 1 : 0)).map((r) => ({ cells: r.cells, url: r.url }));
}

async function classBook(vols: IVol[], cls: string, year: number, put: IClassVol['put']): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('봉사활동');
  ws.addRow([`${year}학년도 ${clsLabel(cls)} 봉사활동 기록`]).font = { bold: true, size: 14 };
  ws.addRow(['편의 기능 앱이 확정된 활동으로 다시 만드는 파일입니다. 여기서 고친 내용은 다음에 덮어써지니, 고칠 것은 앱에서 고쳐 주세요.']).font = { color: { argb: 'FF666666' }, size: 10 };
  const head = ws.addRow(BOOK_HEAD);
  head.font = { bold: true };
  head.eachCell((c) => (c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDEFF7' } }));
  classBookRows(vols, cls, put).forEach((r) => {
    const row = ws.addRow(r.cells);
    if (r.url) {
      const cell = row.getCell(BOOK_HEAD.indexOf('확인서') + 1);
      cell.value = { text: '확인서 열기', hyperlink: r.url };
      cell.font = { color: { argb: 'FF0563C1' }, underline: true };
    }
  });
  [9, 6, 10, 22, 13, 13, 6, 12, 26, 44, 14, 10, 12, 14].forEach((w, i) => (ws.getColumn(i + 1).width = w));
  ws.views = [{ state: 'frozen', ySplit: 3 }];
  const buf = (await wb.xlsx.writeBuffer()) as unknown as ArrayBufferView | ArrayBuffer;
  if (buf instanceof ArrayBuffer) return buf;
  return (buf.buffer as ArrayBuffer).slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

/** '내용이 달라요': 담임이 담당 선생님께 보내는 채팅 */
export async function askFix(graph: Graph, me: { id: string; displayName: string }, vol: IVol, cls: string, text: string, appLink?: string): Promise<void> {
  const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\n/g, '<br>');
  const user = await graph.findUser(vol.by.email || undefined, vol.by.name || undefined);
  if (!user) throw new Error('담당 선생님 계정을 찾지 못했습니다. 채팅으로 직접 알려 주세요.');
  const link = appLink ? `<a href="${esc(appLink)}">대진고 편의 기능 › 봉사활동 기록하기</a>` : '대진고 편의 기능 › 봉사활동 기록하기';
  await graph.sendOneOnOne(
    me.id,
    user.id,
    `<p>🤝 <b>[${esc(vol.name)}]</b> 봉사활동 내용을 확인해 주세요. (${clsLabel(cls)} 담임 ${esc(shortName(me.displayName))} 선생님)</p><p>${esc(text.trim())}</p><p>👉 ${link} › 내가 기록한 활동에서 고치면 담임 선생님께 다시 알릴 수 있습니다.</p>`
  );
}

export const clsOfHr = (h: { grade: number; cls: number }): string => classKey(h.grade, h.cls);
