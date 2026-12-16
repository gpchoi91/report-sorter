import type { IAppSettings } from './config';

/**
 * 학생을 넣을 수 없는 팀(그룹) 판정(12회차 g1, R12F-1·R12C-2·R12F-7).
 * 사용자 결정: 학교 팀즈의 '대진고등학교' 팀(학교 전체 팀)에는 학생이 들어가면 안 된다(코드가 늘 막음, 경고가 아니라 막기).
 * Teams 팀은 곧 Microsoft 365 그룹(팀 id = 그룹 id)이라, '팀에 구성원 넣기'뿐 아니라 학생 계정을 그룹에 넣는 모든 길
 * (학생 계정 엑셀의 '추가 그룹'·'반 그룹' 칸·반마다 고른 그룹, M365 간편 관리센터 '그룹 넣기'·새 학생 계정 '더 넣을 그룹'·되돌리기,
 * 선생님 계정 그룹 바꾸기, 실행기)에서 이 판정 하나를 쓴다. 교사 계정은 넣어도 되므로 학생 계정만 막는다.
 * 이 파일은 다른 서비스를 불러오지 않는다(학생 계정·관리센터 계획 같은 순수 계산에서도 쓰게).
 */

/**
 * 관리자가 목록에서 빼도 코드에서 항상 막는 팀(팀 id, 이름이 바뀌어도 막힘).
 * 0382de37-…: 학교 전체 팀(specialization educationStandard, 관리자가 Graph로 확인한 값)
 */
export const ALWAYS_BLOCKED_TEAMS: readonly string[] = ['0382de37-892d-40df-b144-0e0f3fb93966'];

/** 관리 › 파일·연결 '학생을 넣을 수 없는 팀' 한 줄(설정 파일 noStudentTeams) */
export interface INoStudentTeam {
  id: string;
  /** 알아보기 쉬운 이름(메모, 막는 데는 쓰지 않음) */
  name?: string;
}

const idKey = (v: unknown): string =>
  String(v || '')
    .trim()
    .toLowerCase();

/**
 * 학생 계정 주소 모양(14회차 R14C-6): 학번(3~5자리) 또는 '학년도2자리_학번'으로 시작. 앱(isStudentUpn)과 실행기 No-Student-Rule이
 * 이 정규식 하나를 쓴다(graphRunbook이 글로 넣음). 학생 계정 모양이 바뀌면 여기 한 곳을 고치고 실행기를 다시 준비한다.
 * 실행기 설정의 studentPattern은 학생으로 볼 모양을 더할 뿐 빼지 않는다(앱에서 그 값을 쓰는 곳은 studentUpnRe 설명)
 */
export const STUDENT_UPN_RE = /^(?:\d{2}_)?\d{3,5}@/;

/** 앱 모양만(대소문자 무시, PowerShell -match처럼) */
// eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 코드에 박은 상수(STUDENT_UPN_RE)에 대소문자 무시만 더함
const APP_STUDENT_RE = new RegExp(STUDENT_UPN_RE.source, 'i');

/** JavaScript와 .NET(실행기 PowerShell)에서 뜻이 같은 영문자 이스케이프(\d \w \s \b 등). 그 밖의 \A \z \p \k \e 등은 뜻이 다르거나 .NET이 거절 */
const SAME_ESCAPES = 'dDwWsSbBnrtfvxuc';

/**
 * 실행기 설정 studentPattern을 앱(JavaScript)과 실행기(.NET)가 같은 뜻으로 읽는지(16회차 R16C-6). 쓸 수 없으면 그 까닭, 괜찮으면 undefined.
 * 빈 값·앱 모양 그대로는 괜찮음. JavaScript가 못 읽는 모양, 인라인 옵션 '(?i)'·원자 그룹 '(?>…)'·조건 그룹 등 '(?' 뒤 낯선 것,
 * 문자 묶음 빼기 '[a-z-[aeiou]]', 빈 문자 묶음 '[]'·'[^]', 뜻이 다른 이스케이프(\A \z \Z \G \p \k \e 등)는 거절한다
 */
export function studentPatternProblem(pattern?: string): string | undefined {
  const p = String(pattern || '').trim();
  if (!p || p === STUDENT_UPN_RE.source) return undefined;
  // 먼저 앱·실행기에서 뜻이 다른 구문을 본다('(?i)'처럼 .NET에서만 맞는 모양에 '정규식이 아님'보다 분명한 까닭을 주려고)
  let inClass = false;
  for (let i = 0; i < p.length; i++) {
    const c = p[i];
    if (c === '\\') {
      const n = p[i + 1] || '';
      if (/[A-Za-z]/.test(n) && SAME_ESCAPES.indexOf(n) < 0) return `'\\${n}'는 앱(JavaScript)과 실행기(.NET)에서 뜻이 달라 쓸 수 없습니다`;
      i++;
    } else if (inClass) {
      if (c === ']') inClass = false;
      else if (c === '-' && p[i + 1] === '[') return "문자 묶음 빼기('[a-z-[aeiou]]' 꼴)는 앱(JavaScript)에서 뜻이 달라 쓸 수 없습니다";
    } else if (c === '[') {
      inClass = true;
      const rest = p.slice(i + 1);
      if (/^\^?\]/.test(rest)) return "'[]'·'[^]'는 앱(JavaScript)과 실행기(.NET)에서 뜻이 달라 쓸 수 없습니다";
      if (rest[0] === '^') i++;
    } else if (c === '(' && p[i + 1] === '?' && !/^(?::|=|!|<=|<!|<[A-Za-z])/.test(p.slice(i + 2)))
      return "'(?' 뒤 옵션·원자 그룹·조건 그룹(예: '(?i)'·'(?>')은 앱(JavaScript)에서 쓸 수 없습니다";
  }
  try {
    // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 관리자가 정한 모양이 읽히는지만 본다
    new RegExp(p).test('');
  } catch {
    return '올바른 정규식이 아닙니다';
  }
  return undefined;
}

/**
 * 학생 계정 판정 정규식(16회차 R16C-6: 앱의 학생 판정은 이 함수와 isStudentUpn 하나로). 실행기 Is-Student-Upn과 같은 규칙:
 * 앱 모양(STUDENT_UPN_RE)은 늘 학생이고, pattern(실행기 설정 studentPattern)은 학생으로 볼 모양을 더할 뿐이다(좁히지 않음).
 * pattern이 studentPatternProblem에 걸리면(잘못됐거나 앱·실행기에서 뜻이 다름) 앱 모양만. 대소문자는 가리지 않는다.
 * 앱에서 pattern을 넘기는 곳: 학생을 넣을 수 없는 팀 막기(M365 관리 센터 그룹 넣기·되돌리기의 다시 넣기), 담임 비밀번호 AU 맞추기,
 * M365 가입 별칭 표시. 그 밖(졸업생·계정 만들기·명단 찾기 등)은 실행기와 같은 일을 하지 않아 앱 모양만 본다.
 * 팀에 구성원 넣기는 학생인지 가리지 않고 수업 팀(educationClass)·막히지 않은 팀에만 넣는다
 */
export function studentUpnRe(pattern?: string): RegExp {
  const p = String(pattern || '').trim();
  if (!p || p === STUDENT_UPN_RE.source || studentPatternProblem(p)) return APP_STUDENT_RE;
  // 앱 모양에 '또는'으로 붙인다(앱 모양에는 잡는 괄호가 없어 뒤 모양의 \1 번호가 그대로)
  // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 관리자가 실행기 설정에 정한 모양을 실행기(PowerShell)와 똑같이 쓴다
  return new RegExp(`(?:${STUDENT_UPN_RE.source})|(?:${p})`, 'i');
}

/**
 * 학생 계정인지(13회차 g2, R13C-5 — 앱 전체에서 이 함수 하나로 판정). 숫자로 시작해도 위 모양이 아니면(교직원 별칭 등) 학생이 아니다.
 * pattern = 실행기 설정 studentPattern(넘기는 곳은 studentUpnRe 설명, R16C-6)
 */
export function isStudentUpn(upn: string | undefined, pattern?: string): boolean {
  return studentUpnRe(pattern).test(String(upn || '').trim().toLowerCase());
}

/** 팀 id 모양(GUID)인지 */
export function isTeamId(v: string): boolean {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test((v || '').trim());
}

/** 설정 파일의 목록(손으로 고치다 깨진 줄은 버리고, 겹친 id는 한 번) */
export function cleanNoStudentTeams(v: unknown): INoStudentTeam[] {
  if (!Array.isArray(v)) return [];
  const seen: { [k: string]: boolean } = {};
  const out: INoStudentTeam[] = [];
  v.forEach((x) => {
    const raw = x && typeof x === 'object' ? (x as INoStudentTeam).id : x;
    const id = typeof raw === 'string' ? raw.trim() : '';
    if (!id || seen[id.toLowerCase()]) return;
    seen[id.toLowerCase()] = true;
    const name = x && typeof x === 'object' && typeof (x as INoStudentTeam).name === 'string' ? (x as INoStudentTeam).name!.trim() : '';
    out.push(name ? { id, name } : { id });
  });
  return out;
}

/** 실제로 막는 팀 id(소문자): 늘 막는 팀 + 관리자가 정한 팀 */
export function noStudentTeamIds(settings?: Pick<IAppSettings, 'noStudentTeams'>): string[] {
  const out = ALWAYS_BLOCKED_TEAMS.map(idKey);
  cleanNoStudentTeams(settings && settings.noStudentTeams).forEach((t) => {
    const k = idKey(t.id);
    if (out.indexOf(k) < 0) out.push(k);
  });
  return out;
}

/** 이 팀이 막힌 팀인지(관리자 목록을 넘기지 않아도 늘 막는 팀은 막힘) */
export function isBlockedTeam(id: string, blocked: readonly string[] | undefined): boolean {
  const k = idKey(id);
  return !!k && (ALWAYS_BLOCKED_TEAMS.some((b) => idKey(b) === k) || (blocked || []).some((b) => idKey(b) === k));
}

/** 학생 계정을 넣으면 안 되는 그룹(팀)인지. 그룹 id = 팀 id. blocked를 주지 않으면 늘 막는 팀만 */
export const isNoStudentGroup = (groupId: string | undefined, blocked?: readonly string[]): boolean => isBlockedTeam(groupId || '', blocked);

/** 막힌 까닭 글에 늘 들어가는 말(막힌 단계를 메일 그룹 명령·실행기 건으로 돌리지 않으려고 알아보는 데도 씀) */
const NO_STUDENT_MARK = '학생을 넣을 수 없는 팀(그룹)';

/** 막힌 까닭(화면·기록에 보이는 말) */
export function noStudentGroupText(name?: string): string {
  const who = String(name || '').trim();
  return `${who ? `'${who}'은(는) ` : ''}${NO_STUDENT_MARK}이라 학생 계정은 넣지 않습니다(학교 전체 팀과 관리 › 파일·연결 '학생을 넣을 수 없는 팀'에 적은 팀).`;
}

/** 이 글이 학생을 넣을 수 없는 팀이라 막은 까닭인지 */
export const isNoStudentNote = (t?: string): boolean => !!t && t.indexOf(NO_STUDENT_MARK) >= 0;

/** 학생 계정을 이 그룹에 넣으면 안 되면 그 까닭, 아니면 undefined */
export function studentGroupBlock(g: { id: string; displayName?: string } | undefined, blocked?: readonly string[]): string | undefined {
  return g && isNoStudentGroup(g.id, blocked) ? noStudentGroupText(g.displayName) : undefined;
}

/**
 * 동시 저장(R12C-12): 두 관리자가 같은 목록을 고쳐도 서로 덮지 않게, 내가 연 뒤 더하거나 뺀(이름을 고친) 줄만 최신 목록에 얹는다.
 * mine = 저장할 목록, base = 화면을 연 때 목록, latest = 지금 파일의 목록
 */
export function mergeNoStudentTeams(mine: unknown, base: unknown, latest: unknown): INoStudentTeam[] {
  const m = cleanNoStudentTeams(mine);
  const b = cleanNoStudentTeams(base);
  const out = cleanNoStudentTeams(latest);
  const has = (list: INoStudentTeam[], id: string): INoStudentTeam | undefined => list.filter((x) => idKey(x.id) === idKey(id))[0];
  b.forEach((x) => {
    if (has(m, x.id)) return;
    const at = out.findIndex((y) => idKey(y.id) === idKey(x.id));
    if (at >= 0) out.splice(at, 1);
  });
  m.forEach((x) => {
    const was = has(b, x.id);
    if (was && JSON.stringify(was) === JSON.stringify(x)) return;
    const at = out.findIndex((y) => idKey(y.id) === idKey(x.id));
    if (at >= 0) out[at] = x;
    else out.push(x);
  });
  return out;
}

/**
 * 설정 파일 저장(config.writeSettingsFile): 칸별로 합친 결과(next)에서 noStudentTeams만 mergeNoStudentTeams로 다시 정한다.
 * 내가 이 칸을 바꾸지 않았으면 next 그대로(최신 파일 값)
 */
export function withNoStudentMerge<T extends Pick<IAppSettings, 'noStudentTeams'>>(next: T, mine: T, base: T, latest: T): T {
  if (JSON.stringify(mine.noStudentTeams) === JSON.stringify(base.noStudentTeams)) return next;
  return { ...next, noStudentTeams: mergeNoStudentTeams(mine.noStudentTeams, base.noStudentTeams, latest.noStudentTeams) };
}

// ---------------------------------------------------------------- 넣기 직전 최신 목록(R12F-7)

type Reader = () => Promise<Pick<IAppSettings, 'noStudentTeams'> | undefined>;
let reader: Reader | undefined;

/** 앱 자료를 읽을 때(config.loadAppData) 설정 파일을 다시 읽는 방법을 정한다. 시험에서는 가짜 reader, 지울 때는 undefined */
export function setNoStudentReader(fn: Reader | undefined): void {
  reader = fn;
}

/**
 * 넣기 직전에 설정 파일을 다시 읽어 최신 금지 목록을 쓴다(앱을 열어 둔 사이 관리자가 더한 팀도 막음).
 * 늘 막는 팀 + 넘겨받은 목록(앱을 열 때 읽은 값) + 지금 파일 값(보호값을 얹은 값)을 합친다(안전 쪽: 막는 쪽으로).
 * 다시 읽지 못해도 넘겨받은 목록과 늘 막는 팀으로 막는다
 */
export async function latestNoStudentTeamIds(known?: readonly string[]): Promise<string[]> {
  const out = noStudentTeamIds();
  const add = (k: string): void => {
    const x = idKey(k);
    if (x && out.indexOf(x) < 0) out.push(x);
  };
  (known || []).forEach(add);
  if (reader) {
    try {
      const s = await reader();
      if (s) noStudentTeamIds(s).forEach(add);
    } catch {
      /* 다시 읽지 못하면 아는 목록으로 */
    }
  }
  return out;
}
