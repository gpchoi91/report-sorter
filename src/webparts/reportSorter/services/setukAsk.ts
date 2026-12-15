import { Graph, IDriveItem } from './graph';
import { IStoreLocation, StoreConflictError, readJsonTagged, writeJson, writeJsonIf } from './store';
import { pool, safeName } from './circular';

/**
 * 1.72.0 전출·전학 학생 세특 작성 부탁 기록과 '✅ 작성했어요' 표시(사용자 요청 2026-12-10).
 * 앱 설정 폴더 '우리 반/세특 부탁/' 한 폴더에 파일만 둔다(폴더 한 번 읽기로 누가 받았고 누가 썼는지 안다).
 *  - '{번호}.json'            : 부탁 전체(학생·마감·담임·받는 선생님과 과목)
 *  - '{번호} 받음 {이메일}.json' : 받는 선생님마다 한 개(그 선생님 몫 내용). 처음 화면에서 '내 부탁'을 찾을 때 쓴다
 *  - '{번호} 완료 {이메일}.json' : 받은 선생님이 '✅ 작성했어요'를 누르면 생김(한 분에 하나라 서로 덮어쓰지 않음)
 * 번호 = YYYYMMDD-HHMMSS-학번-글자4개(학번으로 반을 안다).
 */
export const ASK_DIR = '우리 반/세특 부탁';
const RECV = ' 받음 ';
const DONE = ' 완료 ';

export interface IAskTeacher {
  name: string;
  email: string;
  /** 이 선생님이 쓸 과목(동아리는 '…(동아리)') */
  subjects: string[];
}

export interface ISetukAsk {
  id: string;
  /** 만든 때(ISO) */
  at: string;
  grade: number;
  cls: number;
  student: { id: string; name: string };
  /** 전출 또는 전학 */
  kind: string;
  /** 학생이 나가는 날(YYYY-MM-DD, 모르면 '') */
  date: string;
  /** 세특 마감(YYYY-MM-DD) */
  due: string;
  from: { name: string; email: string };
  to: IAskTeacher[];
  /** 담임 명단 학년도(C-9: 2월에 새 학년도 명단으로 바꾼 뒤 만든 부탁도 그 학년도로). 없으면 만든 날로 셈 */
  year?: number;
}

/** 부탁의 학년도: 적어 둔 명단 학년도, 없으면 만든 날로 */
export function askYearOf(a: Pick<ISetukAsk, 'id' | 'year'>): number {
  return typeof a.year === 'number' && isFinite(a.year) ? a.year : askYear(a.id);
}

/** 받은 선생님 한 분 몫 */
export interface IMyAsk {
  id: string;
  grade: number;
  cls: number;
  student: { id: string; name: string };
  kind: string;
  date: string;
  due: string;
  from: { name: string; email: string };
  subjects: string[];
  /** 작성했어요를 누른 때(없으면 아직) */
  doneAt?: string;
}

export interface IAskState {
  ask: ISetukAsk;
  /** 이메일(소문자) → 누른 때 */
  done: { [email: string]: string };
}

const lower = (s: string | undefined): string => (s || '').trim().toLowerCase();
const pad = (n: number): string => String(n).padStart(2, '0');

/** 번호 만들기 */
export function askId(at: Date, studentId: string, rand: string = Math.random().toString(36).slice(2, 6)): string {
  const d = `${at.getFullYear()}${pad(at.getMonth() + 1)}${pad(at.getDate())}`;
  const t = `${pad(at.getHours())}${pad(at.getMinutes())}${pad(at.getSeconds())}`;
  const r = (rand.replace(/[^a-z0-9]/gi, '') + 'xxxx').slice(0, 4).toLowerCase();
  return `${d}-${t}-${studentId.replace(/\D/g, '').slice(-5)}-${r}`;
}

const ID_RE = /^(\d{8})-(\d{6})-(\d{5})-([a-z0-9]{4})$/;

/** 번호에서 학년·반·학번 */
export function askClass(id: string): { grade: number; cls: number; studentId: string } | undefined {
  const m = ID_RE.exec(id);
  if (!m) return undefined;
  const sid = m[3];
  const grade = +sid[0];
  const cls = +sid.slice(1, 3);
  if (!(grade >= 1 && grade <= 3 && cls >= 1)) return undefined;
  return { grade, cls, studentId: sid };
}

/** 번호 날짜의 학년도(3월~다음 해 2월). 모르면 NaN */
export function askYear(id: string): number {
  const m = ID_RE.exec(id);
  if (!m) return NaN;
  const y = +m[1].slice(0, 4);
  const mo = +m[1].slice(4, 6);
  return mo >= 3 ? y : y - 1;
}

/** 파일 이름 → 무슨 파일인지. 모르는 이름이면 undefined */
export function parseAskName(name: string): { id: string; kind: 'main' | 'recv' | 'done'; email?: string } | undefined {
  if (!/\.json$/i.test(name)) return undefined;
  const base = name.replace(/\.json$/i, '');
  if (ID_RE.test(base)) return { id: base, kind: 'main' };
  for (const [sep, kind] of [
    [RECV, 'recv'],
    [DONE, 'done']
  ] as [string, 'recv' | 'done'][]) {
    const i = base.indexOf(sep);
    if (i > 0) {
      const id = base.slice(0, i);
      const email = lower(base.slice(i + sep.length));
      if (ID_RE.test(id) && email.indexOf('@') > 0) return { id, kind, email };
    }
  }
  return undefined;
}

export interface IAskFiles {
  main?: IDriveItem;
  recv: { [email: string]: IDriveItem };
  done: { [email: string]: IDriveItem };
}

/** 폴더 안 파일들을 번호별로 묶기 */
export function groupAskFiles(items: IDriveItem[]): { [id: string]: IAskFiles } {
  const out: { [id: string]: IAskFiles } = {};
  for (const it of items) {
    if (it.folder) continue;
    const p = parseAskName(it.name || '');
    if (!p) continue;
    const g = (out[p.id] = out[p.id] || { recv: {}, done: {} });
    if (p.kind === 'main') g.main = it;
    else if (p.kind === 'recv') g.recv[p.email!] = it;
    else g.done[p.email!] = it;
  }
  return out;
}

export const recvFile = (id: string, email: string): string => `${id}${RECV}${safeName(lower(email))}.json`;
export const doneFile = (id: string, email: string): string => `${id}${DONE}${safeName(lower(email))}.json`;

/**
 * 보낸 결과로 부탁 기록 만들기(학생 한 명에 하나). 받는 분 이메일이 없거나 그 학생 과목이 없는 분은 뺀다.
 * targets: 실제로 보낸 분만 넘긴다.
 */
export function buildAsks(o: {
  at: Date;
  grade: number;
  cls: number;
  kind: string;
  due: string;
  from: { name: string; email: string };
  students: { id: string; name: string; date?: string }[];
  targets: { name: string; email: string; items: { id: string; name: string; date: string; kind: string; periods: { subject: string }[] }[] }[];
  rand?: () => string;
}): ISetukAsk[] {
  const out: ISetukAsk[] = [];
  const used: { [id: string]: boolean } = {};
  for (const s of o.students) {
    const to: IAskTeacher[] = [];
    let date = s.date || '';
    for (const t of o.targets) {
      const email = lower(t.email);
      if (!email || email.indexOf('@') <= 0) continue;
      const subjects: string[] = [];
      for (const it of t.items)
        if (it.id === s.id && it.name === s.name && it.kind === o.kind) {
          if (!date && it.date) date = it.date;
          it.periods.forEach((p) => p.subject && subjects.indexOf(p.subject) < 0 && subjects.push(p.subject));
        }
      if (!subjects.length) continue;
      const have = to.find((x) => x.email === email);
      if (have) subjects.forEach((x) => have.subjects.indexOf(x) < 0 && have.subjects.push(x));
      else to.push({ name: t.name, email, subjects });
    }
    if (!to.length) continue;
    // 학번이 이 반 모양(학년+반 두 자리+번호)이 아니면 번호로 반을 알 수 없어 기록하지 않는다
    const c = askClass(askId(o.at, s.id, 'xxxx'));
    if (!c || c.grade !== o.grade || c.cls !== o.cls) continue;
    let id = askId(o.at, s.id, o.rand ? o.rand() : undefined);
    for (let k = 0; used[id] && k < 20; k++) id = askId(o.at, s.id, o.rand ? o.rand() : undefined);
    if (used[id]) continue;
    used[id] = true;
    out.push({ id, at: o.at.toISOString(), grade: o.grade, cls: o.cls, student: { id: s.id, name: s.name }, kind: o.kind, date, due: o.due, from: { name: o.from.name, email: lower(o.from.email) }, to });
  }
  return out;
}

/** 세특 부탁과 함께 보낸 채팅의 받는 분 한 분(보낸 때의 과목·날짜 그대로) */
export interface IAskSentTarget {
  name: string;
  email: string;
  /** 같은 이름 선생님께 함께 간 채팅이면 그 수(기록하지 않음) */
  shared: number;
  items: { id: string; name: string; date: string; kind: string; periods: { subject: string }[] }[];
}

/**
 * 보낸 때의 세특 부탁 내용(2.4.1 C-3). 기록을 남기지 못해 '기록만 다시 남기기'를 누를 때
 * 지금 화면(고른 학생·종류·마감·날짜)이 아니라 이 내용 그대로 다시 만든다.
 */
export interface IAskSnapshot {
  /** 보낸 내용 서명(같은 내용으로 못 보낸 분께 더 보내면 받는 분만 이어 붙임) */
  sig: string;
  grade: number;
  cls: number;
  kind: string;
  due: string;
  from: { name: string; email: string };
  students: { id: string; name: string; date?: string }[];
  targets: IAskSentTarget[];
}

/** 보낸 때 내용을 떼어 둔다(나중에 화면 값이 바뀌어도 이 사본은 그대로) */
export function askSnapshot(o: Omit<IAskSnapshot, 'targets'> & { targets: IAskSentTarget[] }): IAskSnapshot {
  return {
    sig: o.sig,
    grade: o.grade,
    cls: o.cls,
    kind: o.kind,
    due: o.due,
    from: { name: o.from.name, email: o.from.email },
    students: o.students.map((x) => ({ id: x.id, name: x.name, ...(x.date ? { date: x.date } : {}) })),
    targets: o.targets.map((t) => ({
      name: t.name,
      email: t.email,
      shared: t.shared,
      items: t.items.map((it) => ({ id: it.id, name: it.name, date: it.date, kind: it.kind, periods: it.periods.map((p) => ({ subject: p.subject })) }))
    }))
  };
}

/**
 * 다시 남길 내용 모으기: 같은 내용(sig)으로 더 보낸 분은 처음 보낸 내용에 받는 분만 더하고(이메일이 같으면 한 번),
 * 내용이 다르면 새로 보낸 내용으로 바꾼다.
 */
export function joinAskSnapshot(prev: IAskSnapshot | undefined, next: IAskSnapshot): IAskSnapshot {
  if (!prev || prev.sig !== next.sig) return next;
  const targets = prev.targets.slice();
  next.targets.forEach((t) => !targets.some((x) => lower(x.email) === lower(t.email)) && targets.push(t));
  return { ...prev, targets };
}

/** 사본으로 부탁 만들기(같은 이름 선생님께 함께 간 분은 뺌) */
export function asksFromSnapshot(snap: IAskSnapshot, at: Date, rand?: () => string): ISetukAsk[] {
  return buildAsks({
    at,
    grade: snap.grade,
    cls: snap.cls,
    kind: snap.kind,
    due: snap.due,
    from: snap.from,
    students: snap.students,
    targets: snap.targets.filter((t) => !(t.shared > 0)),
    rand
  });
}

/** 같은 학생 부탁에 새로 보낸 분 더하기(이메일이 같으면 과목만 합침). add = 새로 생긴 분 */
export function mergeAsk(old: ISetukAsk, more: ISetukAsk): { ask: ISetukAsk; add: IAskTeacher[] } {
  const to = old.to.map((t) => ({ ...t, subjects: t.subjects.slice() }));
  const add: IAskTeacher[] = [];
  for (const t of more.to) {
    const have = to.find((x) => lower(x.email) === lower(t.email));
    if (have) t.subjects.forEach((s) => have.subjects.indexOf(s) < 0 && have.subjects.push(s));
    else {
      const n = { ...t, subjects: t.subjects.slice() };
      to.push(n);
      add.push(n);
    }
  }
  // 마감일·나가는 날은 새로 보낸 내용으로
  return { ask: { ...old, to, due: more.due || old.due, date: more.date || old.date }, add };
}

/** 부탁 한 건의 쓴 분·안 쓴 분 */
export function askProgress(st: IAskState): { done: (IAskTeacher & { at: string })[]; pending: IAskTeacher[] } {
  const done: (IAskTeacher & { at: string })[] = [];
  const pending: IAskTeacher[] = [];
  for (const t of st.ask.to) {
    const at = st.done[lower(t.email)] || st.done[safeName(lower(t.email))];
    if (at !== undefined) done.push({ ...t, at });
    else pending.push(t);
  }
  return { done, pending };
}

function parse<T>(buf: unknown): T | undefined {
  try {
    // 다른 창(iframe)·테스트 환경의 ArrayBuffer도 받게 instanceof 대신 모양으로 본다
    if (buf instanceof ArrayBuffer || (!!buf && typeof (buf as ArrayBuffer).byteLength === 'number' && typeof (buf as ArrayBuffer).slice === 'function' && !Array.isArray(buf))) {
      const text = new TextDecoder('utf-8').decode(new Uint8Array(buf as ArrayBuffer)).trim();
      return text ? (JSON.parse(text) as T) : undefined;
    }
    return (buf as T) || undefined;
  } catch {
    return undefined;
  }
}

function validAsk(a: ISetukAsk | undefined, id: string): a is ISetukAsk {
  return !!a && a.id === id && !!a.student && typeof a.student.id === 'string' && Array.isArray(a.to);
}

function validMine(a: IMyAsk | undefined, id: string): a is IMyAsk {
  return !!a && a.id === id && !!a.student && typeof a.student.name === 'string' && Array.isArray(a.subjects);
}

export const goneAskError = (): Error => new Error('이 세특 부탁은 담임 선생님이 지웠습니다. 앱을 닫았다 다시 열어 주세요.');

export class SetukAskStore {
  constructor(private graph: Graph, private loc: IStoreLocation) {}

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  private async files(): Promise<{ [id: string]: IAskFiles }> {
    const dir = await this.item(ASK_DIR);
    if (!dir) return {};
    return groupAskFiles(await this.graph.listChildren(this.loc.driveId, dir.id));
  }

  private async read<T>(it: IDriveItem): Promise<T | undefined> {
    return parse<T>(await this.graph.downloadItem(it, this.loc.driveId));
  }

  /** 부탁 기록 남기기: 전체 파일 먼저, 그다음 받는 분마다. 받는 분 파일이 일부 실패하면 그 분들 이름을 돌려준다 */
  public async create(asks: ISetukAsk[]): Promise<{ saved: number; failed: string[] }> {
    let saved = 0;
    const failed: string[] = [];
    for (const a of asks) {
      if (await this.item(`${ASK_DIR}/${a.id}.json`)) throw new Error('같은 번호의 세특 부탁이 이미 있습니다. 다시 보내 주세요.');
      await writeJson(this.graph, this.loc, `${ASK_DIR}/${a.id}.json`, a);
      saved++;
      await pool(a.to, 4, async (t) => {
        const mine: IMyAsk = { id: a.id, grade: a.grade, cls: a.cls, student: a.student, kind: a.kind, date: a.date, due: a.due, from: a.from, subjects: t.subjects };
        try {
          await writeJson(this.graph, this.loc, `${ASK_DIR}/${recvFile(a.id, t.email)}`, mine);
        } catch {
          failed.push(`${t.name}(${a.student.name})`);
        }
      });
    }
    return { saved, failed };
  }

  /**
   * 같은 학생 부탁을 다시 보냈을 때: 전체 파일을 새 내용(받는 분·과목·마감)으로 쓰고 받는 분 파일을 모두 다시 쓴다
   * (지난번에 못 쓴 받는 분 파일도 이때 채워진다).
   */
  public async extend(more: ISetukAsk): Promise<{ failed: string[] }> {
    // 판(eTag)과 함께 읽어 최신 부탁에 얹고, 그 판일 때만 쓴다(C-15: 두 분이 동시에 연장해도 한쪽 받는 분이 사라지지 않게)
    const rel = `${ASK_DIR}/${more.id}.json`;
    let a: ISetukAsk | undefined;
    for (let attempt = 0; !a; attempt++) {
      const cur = await readJsonTagged<ISetukAsk>(this.graph, this.loc, rel);
      if (!cur.value || !cur.tag) throw goneAskError();
      const next = validAsk(cur.value, more.id) ? mergeAsk(cur.value, more).ask : more;
      try {
        await writeJsonIf(this.graph, this.loc, rel, next, cur.tag);
        a = next;
      } catch (e) {
        if (!(e instanceof StoreConflictError) || attempt >= 2) throw e;
      }
    }
    const failed: string[] = [];
    const done = a;
    await pool(done.to, 4, async (t) => {
      const mine: IMyAsk = { id: done.id, grade: done.grade, cls: done.cls, student: done.student, kind: done.kind, date: done.date, due: done.due, from: done.from, subjects: t.subjects };
      try {
        await writeJson(this.graph, this.loc, `${ASK_DIR}/${recvFile(done.id, t.email)}`, mine);
      } catch {
        failed.push(`${t.name}(${done.student.name})`);
      }
    });
    return { failed };
  }

  /** 나에게 온 부탁(작성 표시 여부 포함). 읽다가 깨진 파일은 failed로 센다 */
  public async mine(emails: string | string[], year?: number): Promise<{ items: IMyAsk[]; failed: number }> {
    // 메일(mail)과 로그인 주소(UPN)가 다른 분도 있어 둘 다로 찾는다
    const mes = (Array.isArray(emails) ? emails : [emails]).map((e) => safeName(lower(e))).filter((e, i, a) => !!e && a.indexOf(e) === i);
    if (!mes.length) return { items: [], failed: 0 };
    const all = await this.files();
    const who = (id: string): string | undefined => mes.find((e) => !!all[id].recv[e]);
    // 그 학년도 부탁 + 앞 학년도(2월에 보내 3월에 마감 등)의 아직 안 쓴 부탁
    const yr = (id: string): boolean => year === undefined || askYear(id) === year || (askYear(id) === year - 1 && !all[id].done[who(id)!]);
    const ids = Object.keys(all).filter((id) => !!who(id) && !!all[id].main && yr(id));
    let failed = 0;
    const got = await pool(ids, 6, async (id) => {
      const g = all[id];
      const me = who(id)!;
      const a = await this.read<IMyAsk>(g.recv[me]).catch(() => undefined);
      if (!validMine(a, id)) {
        failed++;
        return undefined;
      }
      const d = g.done[me];
      return d ? { ...a, doneAt: d.lastModifiedDateTime || '' } : { ...a, doneAt: undefined };
    });
    return { items: got.filter((x): x is IMyAsk => !!x).sort((a, b) => (a.due < b.due ? -1 : a.due > b.due ? 1 : a.id < b.id ? -1 : 1)), failed };
  }

  /** 우리 반 부탁 현황(최근 것부터) */
  public async ofClass(grade: number, cls: number, year?: number): Promise<{ items: IAskState[]; failed: number }> {
    const all = await this.files();
    const ids = Object.keys(all).filter((id) => {
      const c = askClass(id);
      // 학년도가 바뀌면 같은 '2-1'이라도 다른 반이라 그 학년도 부탁만
      // 명단 학년도를 적은 부탁은 만든 날의 학년도와 하루 이틀 어긋날 수 있어(2월) 앞뒤 해까지 읽은 뒤 거른다
      return !!c && c.grade === grade && c.cls === cls && !!all[id].main && (year === undefined || Math.abs(askYear(id) - year) <= 1);
    });
    let failed = 0;
    const got = await pool(ids, 6, async (id) => {
      const g = all[id];
      const a = await this.read<ISetukAsk>(g.main!).catch(() => undefined);
      if (!validAsk(a, id)) {
        failed++;
        return undefined;
      }
      const done: { [email: string]: string } = {};
      Object.keys(g.done).forEach((e) => (done[e] = g.done[e].lastModifiedDateTime || ''));
      return { ask: a, done };
    });
    return {
      items: got.filter((x): x is IAskState => !!x && (year === undefined || askYearOf(x.ask) === year)).sort((a, b) => (a.ask.id < b.ask.id ? 1 : -1)),
      failed
    };
  }

  /** ✅ 작성했어요. 부탁이 지워졌거나 받은 분이 아니면 오류. 이미 눌렀으면 그대로 */
  public async markDone(id: string, me: { name: string; email: string; alt?: string }): Promise<string> {
    const cands = [me.email, me.alt || ''].map(lower).filter((e, i, a) => !!e && a.indexOf(e) === i);
    if (!cands.length) throw new Error('계정 메일을 몰라 표시할 수 없습니다.');
    if (!(await this.item(`${ASK_DIR}/${id}.json`))) throw goneAskError();
    let em = '';
    for (const c of cands) if (!em && (await this.item(`${ASK_DIR}/${recvFile(id, c)}`))) em = c;
    if (!em) throw new Error('이 세특 부탁을 받은 분이 아니라 표시할 수 없습니다.');
    const have = await this.item(`${ASK_DIR}/${doneFile(id, em)}`);
    if (have) return have.lastModifiedDateTime || '';
    const at = new Date().toISOString();
    await writeJson(this.graph, this.loc, `${ASK_DIR}/${doneFile(id, em)}`, { name: me.name, email: em, at });
    return at;
  }

  /** 작성 표시 되돌리기 */
  public async undoDone(id: string, me: { email: string; alt?: string }): Promise<void> {
    for (const e of [me.email, me.alt || ''].map(lower).filter((x) => !!x)) {
      const it = await this.item(`${ASK_DIR}/${doneFile(id, e)}`);
      if (it) await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${it.id}`);
    }
  }

  /** 부탁 지우기(담임·관리자): 그 번호 파일 모두. 지운 개수 */
  public async remove(id: string): Promise<number> {
    const g = (await this.files())[id];
    if (!g) return 0;
    const list = [g.main, ...Object.keys(g.recv).map((k) => g.recv[k]), ...Object.keys(g.done).map((k) => g.done[k])].filter((x): x is IDriveItem => !!x);
    // 받는 분 파일부터 지우고 전체 파일은 마지막에: 중간에 멈추면 전체 파일이 남아 현황 탭에서 다시 지울 수 있다
    const main = g.main;
    await pool(
      list.filter((x) => x !== main),
      4,
      (x) => this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${x.id}`)
    );
    if (main) await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${main.id}`);
    return list.length;
  }
}
