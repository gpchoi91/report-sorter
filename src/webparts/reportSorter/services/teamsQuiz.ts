import { Graph, IDriveItem, getAllPages, isStatus } from './graph';
import { IStudent, toStudentId } from './classify';
import { ISurveyParse, timeValue } from './survey';
import { IWorkResult, eduPages } from './teamsWork';

/**
 * 보고서 올리기 '팀즈 과제에서 가져오기' › 퀴즈로 낸 과제: Forms의 'Excel에서 열기'로 원드라이브·쉐어포인트에 모인 응답 엑셀을 골라 읽는다.
 * 반별로 나누기·저장·담임 채팅은 '설문 결과 모으기'(survey.ts·SurveyView)를 그대로 쓴다.
 *  - Forms 응답을 읽는 공식 API는 없어 엑셀만 읽는다(비공식 formapi는 쓰지 않음).
 *  - 엑셀 자리(공식 문서 'Microsoft Forms and Excel workbooks'): 개인 양식은 원드라이브, 그룹 양식은 쉐어포인트(팀 파일).
 *    그런데 팀즈 과제로 낸 퀴즈(수업 팀이 주인인 사본)는 실제로는 팀 파일에 생기지 않고 컴퓨터로 내려받아졌다(2026-12-25 확인).
 *    그래서 목록에서 고르기와 내려받은 엑셀 끌어 놓기를 함께 둔다.
 *  - 새 답은 Forms에서 'Excel에서 열기'를 누르거나 엑셀을 다시 열 때 채워진다(같은 문서). 앱은 엑셀을 열어 줄 수 없으므로
 *    팀즈 과제에 낸 학생과 엑셀의 답을 견줘, 엑셀에 아직 없는 학생을 보내기 전에 알린다.
 * 파일 읽기는 평소 권한(Sites.ReadWrite.All)으로만 한다. 새 권한은 필요 없음.
 */

export interface IAnswerBook {
  driveId: string;
  id: string;
  name: string;
  webUrl: string;
  modified?: string;
  /** me = 내 원드라이브, team = 수업 팀 파일, link = 붙여 넣은 주소 */
  place: 'me' | 'team' | 'link';
}

type G = Pick<Graph, 'call'>;
type Raw = IDriveItem & { parentReference?: { driveId?: string } };

const SELECT = '$select=id,name,webUrl,lastModifiedDateTime,file,folder,parentReference&$top=200';
const isBook = (name: string): boolean => /\.xlsx$/i.test(name) && name.indexOf('~$') !== 0;

/** 찾는 말: 글자·숫자만 남기고 앞 40자(검색 식에 특수 글자가 들어가지 않게) */
export const searchWord = (title: string): string =>
  title.normalize('NFC').replace(/[^0-9A-Za-z가-힣ㄱ-ㅎㅏ-ㅣ]+/g, ' ').trim().slice(0, 40).trim();

const squash = (s: string): string => s.normalize('NFC').replace(/[^0-9A-Za-z가-힣]/g, '').toLowerCase();

/** 엑셀 이름이 과제 이름과 닮았는지(목록 맨 앞에 보임) */
export function looksLike(book: string, title: string): boolean {
  const a = squash(book.replace(/\.xlsx$/i, ''));
  const b = squash(title);
  // 엑셀 이름이 더 짧을 때는 과제 이름의 절반은 넘어야(‘퀴즈.xlsx’가 모든 퀴즈와 닮은 것이 되지 않게)
  return a.length > 1 && b.length > 1 && (a.indexOf(b) >= 0 || (b.indexOf(a) >= 0 && a.length * 2 >= b.length));
}

/** Forms 첫 화면(퀴즈 주소를 모를 때) */
export const FORMS_HOME = 'https://forms.cloud.microsoft/';

const FORMS_URL = /https:\/\/(?:forms\.cloud\.microsoft|forms\.office\.com|forms\.microsoft\.com)\/[^\s"'<>]+/gi;

/** 글 속의 Forms 주소에서 양식 id들. 학생용 답하기 주소와 선생님용 주소가 같은 id를 쓴다 */
export function formIdsIn(text: string): string[] {
  const out: string[] = [];
  (text.match(FORMS_URL) || []).forEach((u) => {
    const m = /[?&](?:id|formid)=([^&#]+)/i.exec(u);
    if (!m) return;
    let id = m[1];
    try {
      id = decodeURIComponent(id);
    } catch {
      /* 이미 풀린 글 */
    }
    if (/^[\w\-.$@!*=+%]{20,400}$/.test(id) && out.indexOf(id) < 0) out.push(id);
  });
  return out;
}

/** 선생님용 '응답' 화면 주소(학생이 답하는 ResponsePage가 아님) */
export const formAnswersUrl = (id: string): string => `${FORMS_HOME}Pages/DesignPageV2.aspx?subpage=design&id=${encodeURIComponent(id)}&analysis=true`;

const textsOf = (v: unknown, depth: number = 0): string[] =>
  typeof v === 'string' ? [v] : v && typeof v === 'object' && depth < 4 ? ([] as string[]).concat(...Object.keys(v).map((k) => textsOf((v as { [k: string]: unknown })[k], depth + 1))) : [];

/**
 * 과제에 붙은 퀴즈의 응답 화면 주소. 과제 자료(EduAssignments.ReadBasic)에 Forms 양식이 꼭 하나일 때만 그 퀴즈로,
 * 없거나 여럿이거나 읽지 못하면 undefined(화면은 Forms 첫 화면으로 연다)
 */
export async function quizAnswersUrl(graph: G, classId: string, assignmentId: string): Promise<string | undefined> {
  const list = await eduPages<{ resource?: unknown }>(graph as Graph, `/education/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/resources`);
  const ids: string[] = [];
  list.forEach((r) => textsOf(r.resource).forEach((t) => formIdsIn(t).forEach((id) => ids.indexOf(id) < 0 && ids.push(id))));
  return ids.length === 1 ? formAnswersUrl(ids[0]) : undefined;
}

/**
 * 내 원드라이브와 수업 팀 파일의 엑셀을 찾는다. 과제 이름과 닮은 것 먼저, 그다음 최근에 고친 것부터.
 * 방금 만든 엑셀은 검색에 늦게 나오므로 맨 위 폴더(Forms가 두는 곳)는 검색 없이 목록으로도 본다.
 * 네 곳 가운데 일부만 실패하면 나온 것만 보이고 failed로 알린다. 모두 실패하면 오류
 */
export async function listAnswerBooks(graph: G, teamId: string, title: string): Promise<{ books: IAnswerBook[]; failed: boolean }> {
  const word = searchWord(title);
  const spots: { place: 'me' | 'team'; path: string }[] = [];
  ([
    ['me', '/me/drive'],
    ['team', `/groups/${encodeURIComponent(teamId)}/drive`]
  ] as ['me' | 'team', string][]).forEach(([place, base]) => {
    spots.push({ place, path: `${base}/root/children?${SELECT}` });
    spots.push({ place, path: `${base}/root/search(q='${encodeURIComponent(word || 'xlsx')}')?${SELECT}` });
  });
  let firstError: unknown;
  let bad = 0;
  const lists = await Promise.all(
    spots.map((s) =>
      // 맨 위 폴더에 파일이 많아도 끝까지 본다(방금 만든 엑셀이 뒤쪽에 있을 수 있음)
      (s.path.indexOf('/children?') > 0 ? getAllPages<Raw>(graph, s.path) : graph.call<{ value?: Raw[] }>('GET', s.path))
        .then((r) => (r.value || []).map((x) => ({ x, place: s.place })))
        .catch((e) => {
          // 원드라이브를 아직 만들지 않은 계정·파일이 없는 팀은 없는 것으로 본다
          if (!isStatus(e, 404)) {
            bad++;
            firstError = firstError || e;
          }
          return [] as { x: Raw; place: 'me' | 'team' }[];
        })
    )
  );
  if (bad === spots.length) throw firstError;
  const seen = new Map<string, IAnswerBook>();
  lists.forEach((l) =>
    l.forEach(({ x, place }) => {
      const driveId = x.parentReference && x.parentReference.driveId;
      if (x.folder || !driveId || !isBook(x.name || '')) return;
      const k = `${driveId}/${x.id}`;
      if (!seen.has(k)) seen.set(k, { driveId, id: x.id, name: x.name, webUrl: x.webUrl, modified: x.lastModifiedDateTime, place });
    })
  );
  const books = Array.from(seen.values()).sort(
    (a, b) => Number(looksLike(b.name, title)) - Number(looksLike(a.name, title)) || String(b.modified || '').localeCompare(String(a.modified || ''))
  );
  return { books, failed: bad > 0 };
}

/** 붙여 넣은 엑셀 주소로 찾기 */
export async function bookFromLink(graph: Pick<Graph, 'resolveShare'>, link: string): Promise<IAnswerBook> {
  const url = link.trim();
  if (!/^https:\/\/[^/\s]+\.sharepoint\.com\/\S+$/i.test(url)) throw new Error('원드라이브나 쉐어포인트에서 연 엑셀의 주소(https://…sharepoint.com/…)를 넣어 주세요.');
  const it = await graph.resolveShare(url);
  if (!isBook(it.name || '')) throw new Error('엑셀 파일(.xlsx)의 주소가 아닙니다. Forms의 ‘Excel에서 열기’로 연 엑셀의 주소를 넣어 주세요.');
  return { driveId: it.driveId, id: it.id, name: it.name!, webUrl: it.webUrl, place: 'link' };
}

/** 엑셀을 지금 있는 그대로 다시 읽는다(고친 때도 함께) */
export async function readBook(graph: G, b: IAnswerBook): Promise<{ book: IAnswerBook; data: ArrayBuffer }> {
  const path = `/drives/${encodeURIComponent(b.driveId)}/items/${encodeURIComponent(b.id)}`;
  const it = await graph.call<Raw>('GET', `${path}?$select=id,name,webUrl,lastModifiedDateTime`);
  const data = await graph.call<ArrayBuffer>('GET', `${path}/content`, undefined, undefined, undefined, true);
  return { book: { ...b, name: it.name || b.name, webUrl: it.webUrl || b.webUrl, modified: it.lastModifiedDateTime }, data };
}

export interface IQuizCheck {
  /** 엑셀에 모인 답(줄) 수 */
  rows: number;
  /** 가장 늦게 낸 답의 시각(엑셀에 적힌 그대로) */
  last?: string;
  /** 팀즈 과제에는 냈는데 엑셀에 답이 없는 학생: 엑셀을 열어 새 답을 채워야 함 */
  behind: IStudent[];
  /** 이 과제를 받은 학생(담임께 가는 응답·안 낸 학생을 이 안에서만 셈). behind는 '안 낸 학생'으로 잘못 알리지 않게 뺌 */
  roster: IStudent[];
}

export function checkQuiz(p: ISurveyParse, work: Pick<IWorkResult, 'sent' | 'missing'>, students: IStudent[]): IQuizCheck {
  let last: string | undefined;
  let lastAt = -Infinity;
  if (p.cols.time >= 0)
    p.table.rows.forEach((row) => {
      const v = timeValue(row[p.cols.time] || '');
      if (v !== undefined && v > lastAt) {
        lastAt = v;
        last = row[p.cols.time];
      }
    });
  const key = (s: { grade: number; cls: number; num: number }): string => toStudentId(s);
  const answered = new Set(p.matched.filter((r) => r.student && !r.outside).map((r) => key(r.student!)));
  // 학번과 이름이 달라 '확인 필요'인 학생도 답은 있는 것
  const check = new Set(p.mismatched.filter((r) => r.student).map((r) => key(r.student!)));
  const missing = new Set(work.missing);
  return {
    rows: p.table.rows.length,
    last,
    behind: students.filter((s) => Object.prototype.hasOwnProperty.call(work.sent, key(s)) && !answered.has(key(s)) && !check.has(key(s))),
    roster: students.filter((s) => answered.has(key(s)) || check.has(key(s)) || missing.has(key(s)))
  };
}
