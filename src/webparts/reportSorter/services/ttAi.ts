import { DAYS } from './schedule';
import { ITtDraft, ITtJob, allSlots, gradesOf, hoursOfJob, isBlk, isJoin, jobsOf, newJobId, pairsOf, parseRange, rangeText, slotKey, slotOf, slotsText, sortJobs, staffOf, teachersOf, withPeriods } from './ttMake';
import { ITtRow, ITtSheet, sheetName, shortFile } from './ttRead';
import { rowsPrompt, wishPrompt } from './ttAiGuide';
import { josa } from './roleGuard';

/**
 * 코파일럿으로 채우기·말로 고치기(사용자 요청 2026-12-27).
 * 코파일럿은 자료와 말을 정해진 줄(시수|…, 못함|…)로 바꾸는 일만 하고, 이 파일이 그 줄을 읽어 시수와 조건으로 만든다.
 * 선생님이 체크한 것만 들어가고, 시간표를 짜는 것은 앱의 계산(ttSolve)이 한다.
 * 보내는 글은 ttAiGuide.ts에 있다.
 */

// ---------------------------------------------------------------- 오류 글

export type TtAiKind = 'license' | 'consent' | 'popup' | 'login' | 'denied' | 'busy' | 'long' | 'slow' | 'offline' | 'unread' | 'empty' | 'other' | 'key' | 'blocked' | 'credit' | 'model' | 'refused' | 'roster';
const ERR: { [k in TtAiKind]: string } = {
  license: '코파일럿 라이선스가 없어 쓸 수 없습니다. 관리자에게 라이선스를 요청해 주세요.',
  consent: '코파일럿을 쓰려면 권한 허락이 필요합니다. 다시 누르고 뜨는 창에서 허락해 주세요.',
  popup: '권한을 허락하는 창이 막혔습니다. 브라우저에서 팝업을 허용한 뒤 다시 눌러 주세요.',
  login: '로그인이 끝났습니다. 앱을 닫았다 다시 연 뒤 눌러 주세요.',
  denied: '이 계정은 코파일럿을 쓸 권한이 없습니다. 관리자에게 알려 주세요.',
  busy: '지금 코파일럿이 바쁩니다. 1~2분 뒤 다시 눌러 주세요.',
  long: '자료가 길어 끝까지 못 읽었습니다. 학년별로 나눠 올려 주세요.',
  slow: '코파일럿 답이 너무 늦어 멈췄습니다. 잠시 뒤 다시 눌러 주세요.',
  offline: '인터넷이 끊겼습니다. 연결을 확인하고 다시 눌러 주세요.',
  unread: '코파일럿 답을 읽지 못했습니다. 다시 한 번 눌러 주세요.',
  empty: '자료를 올리거나 원하는 내용을 적어 주세요.',
  other: '코파일럿이 답하지 못했습니다. 잠시 뒤 다시 눌러 주세요.',
  key: '클로드 API 키가 맞지 않거나 끝났습니다. 키를 다시 넣어 주세요.',
  blocked: '이 키는 브라우저에서 바로 쓰는 것이 막혀 있습니다. 다른 키를 넣거나 코파일럿을 골라 주세요.',
  credit: '클로드 API에 남은 금액이 없거나 정해 둔 한도에 닿았습니다. 클로드 콘솔에서 확인한 뒤 다시 눌러 주세요.',
  model: '이 키로는 고른 모델을 쓸 수 없습니다. 다른 모델을 골라 주세요.',
  refused: '클로드가 이 내용에는 답하지 않았습니다. 다르게 적거나 다른 모델을 골라 주세요.',
  roster: '학생 명단을 읽지 못해 학생 이름을 가릴 수 없어서 클로드에 보내지 않았습니다. 앱을 새로 고친 뒤 다시 해 주세요.'
};
/** 클로드를 골랐을 때 달라지는 글 */
const ERR_CLAUDE: { [k in TtAiKind]?: string } = {
  denied: '이 키는 클로드를 쓸 권한이 없습니다. 클로드 콘솔에서 키를 확인해 주세요.',
  busy: '지금 클로드가 바쁩니다. 1~2분 뒤 다시 눌러 주세요.',
  long: '클로드 답이 길어 끝까지 오지 않았습니다. 노력을 낮추거나 나눠서 다시 해 주세요.',
  slow: '클로드 답이 너무 늦어 멈췄습니다. 노력을 낮추거나 잠시 뒤 다시 눌러 주세요.',
  offline: '클로드에 연결하지 못했습니다. 인터넷 연결을 확인하고 다시 눌러 주세요.',
  unread: '클로드 답을 읽지 못했습니다. 다시 한 번 눌러 주세요.',
  other: '클로드가 답하지 못했습니다. 잠시 뒤 다시 눌러 주세요.'
};
/** 화면에는 늘 짧은 한 줄(message)만. raw는 관리자가 '자세히'를 열 때만 */
export class TtAiError extends Error {
  public kind: TtAiKind;
  public raw?: string;
  constructor(kind: TtAiKind, raw?: string, by?: 'copilot' | 'claude') {
    super((by === 'claude' && ERR_CLAUDE[kind]) || ERR[kind]);
    Object.setPrototypeOf(this, TtAiError.prototype);
    this.name = 'TtAiError';
    this.kind = kind;
    this.raw = raw && raw !== ERR[kind] ? raw.slice(0, 300) : undefined;
  }
}
/** 어떤 오류든 짧은 한 줄로. 403은 라이선스가 없는 것인지 권한이 없는 것인지 여기서는 알 수 없어 denied로 둔다(askTt가 라이선스를 한 번 더 본다) */
export function ttAiError(e: unknown): TtAiError {
  if (e instanceof TtAiError) return e;
  const x = (e || {}) as { status?: number; message?: string; errorCode?: string; code?: string; name?: string };
  const m = String(x.message || e || '');
  const all = `${x.errorCode || ''} ${x.code || ''} ${x.name || ''} ${m}`;
  const kind = ((): TtAiKind => {
    if (/popup_window_error|empty_window_error|popup.*block|팝업/i.test(all)) return 'popup';
    if (/licen[sc]e|라이선스|라이센스/i.test(m)) return 'license';
    if (/user_cancelled|interaction_in_progress|consent|AADSTS65001|AADSTS90094|AADSTS90008|interaction_required/i.test(all)) return 'consent';
    if (x.status === 401) return 'login';
    if (x.status === 403) return 'denied';
    if (x.status === 429 || x.status === 503 || /TooManyRequests|throttl/i.test(all)) return 'busy';
    if (x.status === 413 || (x.status === 400 && /too (?:long|large|many)|length|limit|exceed|maximum|token/i.test(m))) return 'long';
    if (x.code === 'timeout' || x.status === 504 || x.status === 408) return 'slow';
    if (x.code === 'network') return 'offline';
    if (!x.status && /forbidden|unauthorized|accessdenied/i.test(all)) return 'denied';
    return 'other';
  })();
  return new TtAiError(kind, `${x.status ? `${x.status} ` : ''}${x.code || ''} ${m}`.trim());
}

// ---------------------------------------------------------------- 답 읽기

export interface IAiLine {
  kind: string;
  /** 칸들(종류 다음부터) */
  f: string[];
}
const KINDS = ['시수', '합계', '빼기', '못함', '나옴', '풀기', '피하기', '이어서', '합반', '함께', '정해진', '규칙', '교시', '질문', '안됨'];
const END = /^[^가-힣A-Za-z0-9|]*끝(?:입니다)?[^가-힣A-Za-z0-9]*$/;
/** 칸 안의 꾸밈을 뗀다. [3]처럼 번호만 있는 칸은 줄 번호이므로 남기고, 글에 붙은 [1]은 출처 표시라 뗀다 */
function plain(cell: string): string {
  const t = cell.trim();
  const only = /^\[(\d+(?:\s*[,~-]\s*\d+)*)\]$/.exec(t);
  return only ? only[1] : t.replace(/\[\^?\d+\^?\]/g, '').trim();
}
/** 코파일럿 답 → 줄들. 표나 목록으로 꾸며 와도 읽는다. end = '끝'까지 왔는지(아니면 답이 끊긴 것) */
export function readAnswer(answer: string): { lines: IAiLine[]; end: boolean } {
  const lines: IAiLine[] = [];
  let end = false;
  String(answer || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .split(/\r?\n/)
    .forEach((l) => {
      const clean = l.replace(/｜/g, '|').replace(/\\\|/g, '|').replace(/<\/?[A-Za-z][^>]*>/g, '').replace(/[\ue000-\uf8ff]+/g, '').replace(/\*\*|`/g, '');
      const t = clean
        .replace(/^[\s|>*•·\-#"'“”‘’]+/, '')
        .replace(/^(?:\(?\d+[.)]|[①-⑳])\s*/, '')
        .replace(/^\[([가-힣]+)\]/, '$1')
        .replace(/["'“”‘’\s|]+$/, '');
      if (END.test(plain(t)) || END.test(plain(clean.replace(/\|/g, ' ')))) {
        end = true;
        return;
      }
      const raw = /\|/.test(t) ? t.replace(/^([가-힣]{2,3})\s*[:：]\s*/, '$1|') : t.replace(/\t/g, '|');
      const f = raw.split('|').map(plain);
      const kind = f[0].replace(/\s/g, '');
      // 모양 설명('시수|선생님|학년|…')을 그대로 되돌려 준 줄은 뺀다
      // 종류를 빠뜨리거나 모르는 종류로 적은 줄도 말없이 버리지 않게 '?'로 남긴다
      if (f.length > 3 && /^[가-힣]{2,6}$/.test(kind) && KINDS.indexOf(kind) < 0 && !/^(종류|구분|선생님|성명|교과)$/.test(kind)) lines.push({ kind: '?', f });
      if (f.length < 2 || KINDS.indexOf(kind) < 0 || /^(선생님|학년|부탁한 말|물어볼 말|곳 이름|이름|요일)$/.test(f[1])) return;
      lines.push({ kind, f: f.slice(1) });
    });
  return { lines, end };
}

const tidy = (t: string | undefined): string => String(t || '').normalize('NFKC').replace(/[∼〜～]/g, '~').replace(/[‐-―−]/g, '-').trim();
const WORDS: { [k: string]: number } = { 한: 1, 두: 2, 세: 3, 네: 4, 다섯: 5, 여섯: 6, 일곱: 7, 여덟: 8, 아홉: 9, 열: 10 };

const ALLDAY = '(?:매일|평일|주중|전\\s*요일|모든\\s*요일|요일마다)';
const DAYSET = `(?:${ALLDAY}|[월화수목금](?:\\s*[·,/~\\-]?\\s*[월화수목금])*)`;
const NUMS = '\\d\\s*(?:교시)?(?:\\s*[~\\-·,/]\\s*\\d\\s*(?:교시)?)*(?:\\s*(?:이후|부터|이전|까지))?';
const TIME = `(?:오전|오후|온?종일|하루\\s*종일|하루|전체|모두|전부|첫\\s*교시|마지막\\s*교시|마지막|점심\\s*(?:바로\\s*)?(?:직전|직후|전|앞|뒤|후)|${NUMS})`;
const WHOLE = /^(온?종일|하루종일|하루|전체|모두|전부)$/;
/** '화 5-7, 수 오전', '월·수 종일', '매일 1교시' → 칸들. 알아볼 수 없는 글이 남으면 undefined. lost = 그날 없는 교시 */
export function whenOf(d: ITtDraft, text: string | undefined): { at: string[]; lost: string } | undefined {
  // '15:00', '3시'는 몇 교시인지 알 수 없다
  if (/\d\s*:\s*\d/.test(tidy(text))) return undefined;
  const t = tidy(text)
    .replace(/(?:전|모든)\s*요일|(?<![월화수목금])\s*요일마다|날마다/g, '매일')
    .replace(/매주|마다/g, ' ')
    .replace(/요일/g, '')
    .replace(/(\d)\s*(?:교시)?\s*부터\s*(\d)\s*(?:교시)?\s*(?:까지)?/g, '$1-$2교시')
    .replace(/([월화수목금\d]|교시)\s*(?:그리고|하고|이랑|및|와|과|랑)\s*(?=[월화수목금\d])/g, '$1,')
    .replace(/[():：]/g, ' ')
    .replace(/에|만|은|는/g, ' ')
    .trim();
  const re = new RegExp(`(${DAYSET})?\\s*(${TIME})?`, 'g');
  /** 나온 순서대로. 요일을 되풀이하지 않은 시간은 앞의 요일을 잇는다 */
  const list: { days: number[]; time: string; free: boolean }[] = [];
  let left = t;
  let last = 0;
  /** 시간을 요일보다 먼저 적음 */
  let flipped = false;
  for (let m = re.exec(t); m && re.lastIndex <= t.length; m = re.exec(t)) {
    if (!m[0]) {
      if (re.lastIndex >= t.length) break;
      re.lastIndex++;
      continue;
    }
    if (!m[1] && !m[2]) continue;
    left = left.replace(m[0], ' ');
    const time = (m[2] || '').replace(/\s/g, '');
    const before = list[list.length - 1];
    const near = !!before && !/[,;/]/.test(t.slice(last, m.index));
    last = m.index + m[0].length;
    // '5교시 화', '오전 매일'처럼 시간을 먼저 적은 것
    if (m[1] && !m[2] && before && before.free) {
      before.days = daysIn(m[1]);
      before.free = false;
      flipped = true;
      continue;
    }
    // '오전 화, 오후 목'은 어느 시간이 어느 요일의 것인지 알 수 없다
    if (m[1] && !m[2] && (flipped || (list.length > 1 && list[0].free))) return undefined;
    if (m[1] || !before) {
      list.push({ days: daysIn(m[1]), time, free: !m[1] });
      continue;
    }
    if (WHOLE.test(time)) {
      // '오후 전체', '5교시 이후 종일'의 전체·종일은 앞의 시간을 꾸미는 말
      if (!before.time) before.time = time;
      continue;
    }
    // '화 오후 5교시'는 오후 가운데 5교시
    if (near && /^(오전|오후)$/.test(before.time) && /^\d/.test(time)) before.time = time;
    else list.push({ days: before.days, time, free: false });
  }
  if (!list.length || left.replace(/[\s,;/·및과와.]/g, '')) return undefined;
  const out: { [s: string]: boolean } = {};
  const lost: string[] = [];
  list.forEach((x) =>
    x.days.forEach((q) => {
      periodsIn(x.time, d.periods[q], d.lunch).forEach((p) => (out[slotKey(q, p)] = true));
      if (x.days.length < 5 && /^\d/.test(x.time) && !/이후|부터|이전|까지/.test(x.time)) periodsIn(x.time, 9, d.lunch).filter((p) => p > d.periods[q]).forEach((p) => lost.push(`${DAYS[q]} ${p}교시`));
    })
  );
  const ok = allSlots(d).filter((s) => out[s]);
  return ok.length ? { at: ok, lost: lost.join(', ') } : undefined;
}
export const readWhen = (d: ITtDraft, text: string | undefined): string[] | undefined => (whenOf(d, text) || { at: undefined }).at;
function daysIn(t: string | undefined): number[] {
  const s = String(t || '').replace(/요일|\s/g, '');
  if (!s || new RegExp(ALLDAY).test(s) || /^전|^모든/.test(s)) return [0, 1, 2, 3, 4];
  const out: number[] = [];
  const re = /([월화수목금])(?:[~-]([월화수목금]))?/g;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    const a = DAYS.indexOf(m[1]);
    const b = m[2] ? DAYS.indexOf(m[2]) : a;
    for (let q = Math.min(a, b); q <= Math.max(a, b); q++) if (out.indexOf(q) < 0) out.push(q);
  }
  return out;
}
function periodsIn(t: string, n: number, lunch: number): number[] {
  const all = Array.from({ length: n }, (_, i) => i + 1);
  if (!t || WHOLE.test(t)) return all;
  if (/직전/.test(t)) return all.filter((p) => p === lunch);
  if (/직후|바로/.test(t)) return all.filter((p) => p === lunch + 1);
  if (/오전|점심(전|앞)/.test(t)) return all.filter((p) => p <= lunch);
  if (/오후|점심(뒤|후)/.test(t)) return all.filter((p) => p > lunch);
  if (/첫/.test(t)) return [1];
  if (/마지막/.test(t)) return n ? [n] : [];
  const nums = t.replace(/교시|이후|부터|이전|까지/g, '');
  if (/이후|부터/.test(t)) return all.filter((p) => p >= Number(nums.charAt(0)));
  if (/이전|까지/.test(t) && nums.length === 1) return all.filter((p) => p <= Number(nums));
  const want = parseRange(nums.replace(/[·/]/g, ',').replace(/~/g, '-')) || [];
  return all.filter((p) => want.indexOf(p) >= 0);
}

const none = (s: string | undefined): boolean => !s || /^[-–—?xX]$|^없음$|^모름$/.test(s.trim());
/** '질문' 줄의 고를 것들(과목을 하나씩 적어 오기도 해 넉넉히) */
const optionsOf = (s: string | undefined, most: number = 9): string[] => String(s || '').split(/;/.test(s || '') ? /;/ : /[/,]/).map((x) => x.trim()).filter((x) => !none(x)).slice(0, most);
/** 한 글자만 다른 이름(잘못 적은 이름) */
const closeName = (a: string, b: string): boolean => a.length === b.length && a !== b && a.split('').filter((x, i) => x !== b[i]).length === 1;
const everyone = (s: string | undefined): boolean => /^(전체|모두|전부|모든|전)(학년|반|선생님|교사|교원)?$/.test(tidy(s).replace(/\s/g, '')) || /^(전원|전교사|전교직원)$/.test(tidy(s).replace(/\s/g, ''));
const numOf = (s: string | undefined): number | undefined => {
  const t = tidy(s)
    .replace(/\([^)]*\)/g, '')
    .replace(/^(주|한\s*주에?|일주일에|하루에?|최대)\s*/, '')
    .replace(/\s*(까지|이하|이내|정도|씩)$/, '')
    .trim();
  const w = /^(한|두|세|네|다섯|여섯|일곱|여덟|아홉|열)\s*(?:시간|번|회|교시|개?\s*반)$/.exec(t);
  if (w) return WORDS[w[1]];
  const m = /^(\d{1,2})(?:\.0)?\s*(?:시간|번|회|교시|개?\s*반|개)?$/.exec(t);
  return m ? Number(m[1]) : undefined;
};
const gradeOf = (s: string | undefined): number => Number((/^(?:고)?([1-3])\s*(?:학년)?$/.exec(tidy(s)) || [])[1]) || 0;
/** 학년 칸: '1', '1,2', '1-3', '전체' → [1,2]. 비었으면 [](모든 학년), 못 읽으면 undefined */
function gradesIn(s: string | undefined): number[] | undefined {
  if (none(s) || everyone(s)) return [];
  const l = parseRange(tidy(s).replace(/학년|고/g, '').replace(/[·/;]/g, ',').replace(/~/g, '-'));
  return l && l.every((x) => x <= 3) ? l : undefined;
}
const nameOf = (s: string): string => s.replace(/\s+/g, '').replace(/(?:선생님|교사|쌤|(?<=[가-힣])[Tt])$/, '');
const base = (t: string): string => t.replace(/\(.*\)$/, '');
const tagOf = (t: string): string => (/\((.*)\)$/.exec(t) || ['', ''])[1];
const subOf = (s: string | undefined): string => (none(s) ? '' : String(s).replace(/[_\s]/g, '').slice(0, 12));
const split = (s: string | undefined): string[] => String(s || '').split(/[,·/;]/).map((x) => x.trim()).filter((x) => !!x);
const isO = (s: string | undefined): boolean => /^(o|ㅇ|○|〇|◯|v|✓|✔|예|합반|yes|y)$/i.test(tidy(s));
const uniq = <T>(l: T[]): T[] => l.filter((x, i) => l.indexOf(x) === i);

interface IUnits {
  cls: number[];
  blk: string[];
  /** 글은 있는데 어느 반인지 못 읽음 */
  bad?: boolean;
  /** '전체'라고만 적힘 */
  every?: boolean;
  /** '1-5'처럼 1학년 5반인지 1~5반인지 알 수 없음 */
  dash?: string;
}
/** '1~4', '1,3반', '101', '1-3, 1-4'(학년-반), 'A,D', 'A묶음', '선택1', '전체' → 반 또는 묶음 */
function unitsIn(g: number, s: string | undefined, max: number = 0): IUnits {
  const t = tidy(s)
    .toUpperCase()
    .replace(/\([^)]*\)/g, '')
    .replace(/선택\s*(\d)/g, (_, n: string) => String.fromCharCode(64 + Number(n)))
    .replace(/묶음|블록|블럭|타임|선택(?:과목)?/g, '')
    .replace(/[1-3]\s*학년/g, '')
    .replace(/\s*(?:및|와|과|하고|[;/·&+])\s*/g, ',')
    .replace(/\s*([~-])\s*/g, '$1')
    .trim();
  if (none(t)) return { cls: [], blk: [], ...(none(s) ? {} : { bad: true }) };
  if (everyone(t)) return max ? { cls: Array.from({ length: max }, (_, i) => i + 1), blk: [], every: true } : { cls: [], blk: [], bad: true };
  const az = t.replace(/반/g, '');
  if (/^[A-H](?:[\s,]*[A-H])*$/.test(az)) return { cls: [], blk: uniq(az.match(/[A-H]/g) || []).sort() };
  if (/^[A-H][~-][A-H]$/.test(az)) {
    const [a, b] = [az.charCodeAt(0), az.charCodeAt(2)];
    return b < a ? { cls: [], blk: [], bad: true } : { cls: [], blk: Array.from({ length: b - a + 1 }, (_, i) => String.fromCharCode(a + i)) };
  }
  const list = az.split(/[\s,]+/).filter((x) => !!x);
  // 학년-반으로 적은 것(1-3, 1-4): 모두 그 학년으로 시작하면 반 번호만
  if (g && list.length > 1 && list.every((x) => new RegExp(`^${g}-\\d{1,2}$`).test(x))) return { cls: uniq(list.map((x) => Number(x.split('-')[1]))).sort((a, b) => a - b), blk: [] };
  // 101, 203처럼 교실 번호로 온 것
  const l = (parseRange(list.join(',').replace(/~/g, '-').replace(new RegExp(`(?<!\\d)${g || '[1-3]'}(\\d{2})(?!\\d)`, 'g'), (_, c: string) => String(Number(c)))) || []).filter((c) => c <= 20);
  if (!l.length) return { cls: [], blk: [], bad: true };
  return { cls: l, blk: [], ...(list.length === 1 && new RegExp(`^${g}-\\d{1,2}$`).test(list[0]) ? { dash: list[0] } : {}) };
}

// ---------------------------------------------------------------- 묻기

/** 한 번에 보내는 자료 글자 수. 길면 답이 끊기거나 늦어져 나눠 묻는다 */
export const CHUNK = 3000;
export const MAX_CHUNKS = 16;

/** 어디서 읽은 줄인지(sheet가 -1이면 적은 말) */
export interface IAiGot {
  sheet: number;
  lines: IAiLine[];
  /** 자료를 읽다가 나온 물음에 고른 답. 자료에서 읽은 같은 조건을 이긴다 */
  over?: boolean;
}
export interface IAiRaw {
  got: IAiGot[];
  /** 끝내 못 읽은 부분 */
  failed: string[];
  /** 읽기는 했지만 답이 끝까지 오지 않은 부분 */
  cut?: string[];
  /** 도중에 멈춘 까닭(온 데까지는 보여 준다) */
  why?: string;
}
export const WISH = '적은 내용';
interface IPart {
  sheet: number;
  rows: ITtRow[];
  head: ITtRow[];
}

const letter = (c: number): string => (c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))) + String.fromCharCode(65 + (c % 26));
export const rowText = (r: ITtRow): string => `[${r.n}] ${r.cells.length === 1 && !r.cells[0].c ? r.cells[0].text : r.cells.map((c) => `${letter(c.c)}:${c.text}`).join(' | ')}`;

const firstCol = (rows: ITtRow[]): number => Math.min(...rows.filter((r) => r.cells.length > 1).map((r) => r.cells[0].c), 99);
/** 머리글에서 이름이 적힌 열과 그 줄 번호(차례). 못 찾으면 맨 왼쪽 열 */
export function nameCol(rows: ITtRow[]): { c: number; at: number } {
  for (let i = 0; i < Math.min(rows.length, 60); i++) {
    const x = rows[i].cells.find((q) => rows[i].cells.length > 1 && /^(성명|이름|교사|교사명|교사성명|담당|담당교사|담당자|선생님)(\(.*\))?$/.test(q.text.replace(/\s/g, '')));
    if (x) return { c: x.c, at: i };
  }
  return { c: firstCol(rows), at: -1 };
}
const has = (r: ITtRow, c: number): boolean => r.cells.some((x) => x.c === c);
/** 이어지는 덩이 앞에 붙일 줄: 머리글, 그리고 교과·이름 칸이 빈 줄에서 시작하면 그 칸이 적힌 바로 위의 줄 */
function headFor(all: ITtRow[], from: ITtRow, head: ITtRow[]): ITtRow[] {
  const top = nameCol(all);
  const more: ITtRow[] = [];
  for (let c = firstCol(all); c <= top.c; c++) {
    if (has(from, c)) continue;
    const above = all.filter((r, i) => i > top.at && r.n < from.n && r.cells.length > 1 && has(r, c)).pop();
    if (above && head.indexOf(above) < 0 && more.indexOf(above) < 0) more.push(above);
  }
  return head.concat(more.sort((a, b) => a.n - b.n));
}
/** 표가 바뀌는 줄(이름 칸이 있는 머리글). '교사', '담당'은 직위 열이나 다른 표에도 흔해 과목·반 같은 머리글이 함께 있을 때만 */
const isHead = (r: ITtRow): boolean => {
  const w = r.cells.map((q) => q.text.replace(/\s/g, ''));
  if (w.length < 2) return false;
  if (w.some((x) => /^(성명|이름|교사명|교사성명|담당교사)(\(.*\))?$/.test(x))) return true;
  // 반이 가로로 늘어선 표(칸마다 선생님 이름)
  if (w.filter((x) => /^(\d{1,2}반|[1-3]-\d{1,2}반?)$/.test(x)).length > 2 && w.some((x) => /^(교과|과목|과목명|구분|시수|단위|학점|반|학급)$/.test(x))) return true;
  return w.some((x) => /^(교사|선생님|담당|담당자)$/.test(x)) && (w.some((x) => /^(교과|과목|과목명|담당과목|학년|반|담당반|시수|계|합계)$/.test(x)) || (w.filter((x) => /^[1-3]학년/.test(x)).length > 1 && !w.some((x) => /^\d+([,~-]\d+)*(반|시간)?$/.test(x))));
};
/** 제목이나 학년 줄: 한 칸짜리, 옆으로 합친 것, 1학년·고1이 든 것 */
const isTitle = (r: ITtRow): boolean => r.cells.every((q) => q.text === r.cells[0].text) || r.cells.some((q) => /^고?\s*[1-3]\s*학년|^고\s*[1-3]$/.test(q.text));
/** 머리글 줄과 그 위의 제목·학년 줄(두 줄까지), 아래 세 줄. 성명 칸을 두 줄로 합치면 머리글도 두 줄이다 */
const headAt = (rows: ITtRow[], at: number): ITtRow[] => {
  let a = at;
  while (a > 0 && isHead(rows[a - 1])) a--;
  for (let k = 0; a > 0 && k < 2 && isTitle(rows[a - 1]); k++) a--;
  return rows.slice(a, at + 4);
};
const headOf = (rows: ITtRow[]): ITtRow[] => {
  const { at } = nameCol(rows);
  return at < 5 ? rows.slice(0, Math.max(4, at + 4)) : headAt(rows, at);
};
/** 그 줄이 든 표의 머리글: 표가 여럿이면(학년마다 표 하나) 바로 위의 것 */
const headBy = (rows: ITtRow[], n: number): ITtRow[] => {
  // 새 표의 머리글 줄에서 끊겼으면 그 위의 제목만
  const i0 = rows.findIndex((r) => r.n === n);
  const up = i0 > 0 && isHead(rows[i0]) ? headAt(rows, i0).filter((r) => r.n < n) : [];
  if (up.length) return up;
  const at = rows.reduce((x, r, i) => (r.n < n && isHead(r) ? i : x), -1);
  return (at <= nameCol(rows).at ? headOf(rows) : headAt(rows, at)).filter((r) => r.n < n);
};
/** 이름 칸에 새 선생님이 적힌 줄. 이름 칸을 합친 표는 같은 이름이 줄마다 되풀이되므로 위와 다를 때만(이름 머리글이 없으면 그 칸이 이름인지 몰라 적힌 줄마다) */
const starts = (r: ITtRow, name: { c: number; at: number }, before: ITtRow | undefined): boolean => {
  const at = (x: ITtRow | undefined): string => ((x && x.cells.find((q) => q.c === name.c)) || { text: '' }).text.replace(/\s/g, '');
  return has(r, name.c) && (name.at < 0 || at(r) !== at(before));
};
/** 자료를 덩이로 나눈다. 새 선생님이 시작하는 줄에서만 끊어 한 선생님이 두 덩이로 갈리지 않게 */
export function partsOf(sheets: ITtSheet[]): IPart[] {
  const out: IPart[] = [];
  sheets.forEach((s, sheet) => {
    const name = nameCol(s.rows);
    let cur: ITtRow[] = [];
    let size = 0;
    const push = (): void => {
      if (cur.length) out.push({ sheet, rows: cur, head: cur[0] === s.rows[0] ? [] : headFor(s.rows, cur[0], headBy(s.rows, cur[0].n)) });
      cur = [];
      size = 0;
    };
    s.rows.forEach((r, i) => {
      const n = rowText(r).length + 1;
      if (size + n > CHUNK * 1.6 || (size + n > CHUNK && (starts(r, name, s.rows[i - 1]) || r.cells.length === 1))) push();
      cur.push(r);
      size += n;
    });
    push();
  });
  return out;
}
const isTotal = (r: ITtRow): boolean => r.cells.some((c) => /(?<![통기세])계$|합계|총/.test(c.text));
/** 코파일럿이 쓰지 않은 줄(처음 쓴 줄 뒤에서, 숫자가 든 줄) */
const unused = (rows: ITtRow[], used: (n: number) => boolean): ITtRow[] => {
  const first = rows.find((r) => used(r.n));
  return first ? rows.filter((r) => r.n > first.n && !used(r.n) && !isTotal(r) && r.cells.length > 1 && r.cells.some((c) => /^0*[1-9]\d?(시간)?$/.test(c.text))) : rows;
};
/** 근거 칸의 줄 번호들: '3', '3-5', '6,7' */
function lineNos(s: string | undefined): number[] {
  const t = tidy(s).replace(/번째|줄|행/g, '');
  const l = /^[\d\s,~·/-]+$/.test(t) ? t.split(/[,·/\s]+/).filter((x) => !!x) : t.match(/\d+/g) || [];
  return l.reduce((a: number[], x) => {
    const [p, q] = x.split(/[~-]/).map(Number);
    if (!p) return a;
    return a.concat(q > p && q - p < 60 ? Array.from({ length: q - p + 1 }, (_, i) => p + i) : [p]);
  }, []);
}

export interface IAskTt {
  /** 누구에게 묻는지(없으면 코파일럿). 클로드면 ask가 던지는 오류는 이미 TtAiError */
  by?: 'copilot' | 'claude';
  /** 한 번 묻기 */
  ask: (text: string) => Promise<string>;
  /** 내 계정에 코파일럿 라이선스가 있는지(모르면 undefined). 거절됐을 때만 본다 */
  licensed?: () => Promise<boolean | undefined>;
  draft: ITtDraft;
  sheets: ITtSheet[];
  wish: string;
  on?: (done: number, total: number) => void;
  stopped?: () => boolean;
}
const FATAL: TtAiKind[] = ['license', 'consent', 'popup', 'login', 'denied', 'offline', 'key', 'blocked', 'credit', 'model'];

/** 자료와 말을 나눠 묻고 답을 모은다. 일부만 못 읽었으면 failed에 적고, 하나도 못 읽었으면 까닭을 던진다 */
export async function askTt(o: IAskTt): Promise<IAiRaw> {
  const parts: (IPart | undefined)[] = partsOf(o.sheets);
  if (parts.length > MAX_CHUNKS) throw new TtAiError('long');
  // 적은 말은 자료를 읽은 뒤에(자료에서 찾은 선생님과 과목을 함께 알려 주려고)
  if (o.wish.trim()) parts.push(undefined);
  if (!parts.length) throw new TtAiError('empty');
  const got: IAiGot[] = [];
  const failed: string[] = [];
  const cut: string[] = [];
  let last: TtAiError | undefined;
  let why: string | undefined;
  let done = 0;
  /** 막히는 까닭이 나와 모두 그만둠 */
  let dead = false;
  const stopped = (): boolean => dead || !!(o.stopped && o.stopped());
  const label = (p: IPart): string => `${sheetName(o.sheets[p.sheet])} ${p.rows[0].n}~${p.rows[p.rows.length - 1].n}번째 줄`;
  const known = (): ITtDraft => (got.length ? putTeachers(o.draft, buildAi(o.draft, { got, failed: [] }, o.sheets).teachers) : o.draft);
  const one = async (p: IPart | undefined, depth: number): Promise<void> => {
    if (stopped()) {
      if (why) failed.push(p ? label(p) : WISH);
      return;
    }
    let err: TtAiError;
    let some: IAiLine[] = [];
    try {
      const text = p ? rowsPrompt(o.draft, sheetName(o.sheets[p.sheet]), p.head.map(rowText), p.rows.map(rowText)) : wishPrompt(known(), o.wish);
      const answer = await o.ask(text);
      const r = readAnswer(answer);
      some = r.lines;
      // '끝'이 없어도 자료의 줄을 모두 썼으면 다 온 것
      const nos = (p ? r.lines : []).reduce((l: { [n: number]: boolean }, x) => (lineNos(x.f[x.f.length - 1]).forEach((n) => (l[n] = true)), l), {});
      if (r.end || (p && r.lines.length > 0 && !unused(p.rows, (n) => !!nos[n]).length)) {
        got.push({ sheet: p ? p.sheet : -1, lines: r.lines });
        return;
      }
      if (!p && r.lines.length) {
        got.push({ sheet: -1, lines: r.lines });
        cut.push(WISH);
        return;
      }
      if (o.by !== 'claude' && !r.lines.length && /licen[sc]e|라이선스|라이센스/i.test(answer)) throw new TtAiError('license', answer);
      // 답이 중간에 끊겼거나 모양이 다르다
      err = new TtAiError('unread', answer, o.by);
    } catch (e) {
      err = ttAiError(e);
      if (err.kind === 'denied' && o.licensed && (await o.licensed().catch(() => undefined)) === false) err = new TtAiError('license', err.raw);
      if (FATAL.indexOf(err.kind) >= 0) {
        dead = true;
        // 클로드는 이미 요금을 낸 답이라 버리지 않고 온 데까지 보여 준다
        if (o.by === 'claude' && got.length) {
          why = why || err.message;
          failed.push(p ? label(p) : WISH);
          return;
        }
        throw err;
      }
    }
    last = err;
    // 거절은 나눠 물어도 같고, 클로드는 물을 때마다 요금이 나와 한 번만 나눈다
    if (err.kind !== 'busy' && err.kind !== 'refused' && depth < (o.by === 'claude' ? 1 : 2)) {
      if (p && p.rows.length > 1) {
        const rows = o.sheets[p.sheet].rows;
        const name = nameCol(rows);
        const half = Math.ceil(p.rows.length / 2);
        // 한 선생님이 갈리지 않게 이름이 적힌 줄에서 나눈다
        const near = p.rows.findIndex((r, i) => i >= half && starts(r, name, p.rows[i - 1]));
        const mid = near > 0 ? near : half;
        const head = headFor(rows, p.rows[mid], headBy(rows, p.rows[mid].n));
        await one({ ...p, rows: p.rows.slice(0, mid) }, depth + 1);
        await one({ sheet: p.sheet, head, rows: p.rows.slice(mid) }, depth + 1);
        return;
      }
      if (err.kind === 'unread') return one(p, depth + 1);
    }
    // 되풀이해도 끝까지 오지 않으면 온 것까지는 살리고 알려 준다
    if (p && some.length) {
      got.push({ sheet: p.sheet, lines: some });
      cut.push(label(p));
    } else failed.push(p ? label(p) : WISH);
  };
  const step = async (p: IPart | undefined): Promise<void> => {
    await one(p, 0);
    done++;
    if (o.on && !stopped()) o.on(done, parts.length);
  };
  if (o.on) o.on(0, parts.length);
  // 첫 물음 하나로 권한·라이선스를 먼저 확인하고(창이 여러 번 뜨지 않게) 나머지 자료는 둘씩
  await step(parts[0]);
  const rest = parts.slice(1).filter((p) => !!p);
  const lane = async (): Promise<void> => {
    while (rest.length && !stopped()) await step(rest.shift());
  };
  await Promise.all([lane(), lane()]);
  if (why) rest.forEach((p) => p && failed.push(label(p)));
  if (parts.length > 1 && !parts[parts.length - 1]) {
    if (why && failed.indexOf(WISH) < 0) failed.push(WISH);
    else await step(undefined);
  }
  if (!got.length && last) throw last;
  return { got, failed, cut, ...(why ? { why } : {}) };
}

// ---------------------------------------------------------------- 답 → 채울 것

/** 자료에서 읽은 한 선생님 */
export interface IAiTeacher {
  id: string;
  t: string;
  /** 채우면 이 선생님의 수업이 이렇게 된다 */
  jobs: ITtJob[];
  state: 'new' | 'changed' | 'same';
  /** 바뀐 점 */
  tags: string[];
  /** 확인이 필요한 까닭(있으면 체크를 끈 채로 보여 준다) */
  doubts: string[];
  src: string;
}
/** 적은 말이나 자료에서 찾은 조건 하나 */
export interface IAiCond {
  id: string;
  label: string;
  text: string;
  /** 근거(적은 말이나 줄) */
  src: string;
  doubt?: string;
  /** 쓰는 칸들(교시 수를 늘려야 있는 칸인지 보려고) */
  at?: string[];
  apply: (d: ITtDraft) => ITtDraft;
}
export interface IAiAsk {
  id: string;
  text: string;
  options: string[];
  /** 고른 답을 적은 말에 붙여 다시 물어야 하는 것(코파일럿이 물은 것) */
  again?: boolean;
  /** 앱이 바로 넣는 것이면, 고를 것마다 무엇을 뜻하는지('모두'가 어느 과목들인지) */
  says?: string[];
}
export interface IAiResult {
  teachers: IAiTeacher[];
  conds: IAiCond[];
  asks: IAiAsk[];
  /** 조건으로 바꾸지 못한 말 */
  cant: { text: string; why: string }[];
  notes: string[];
}
/** 물음 → 고른 답 번호 */
export type AiAnswers = { [id: string]: number };

interface IHour {
  t: string;
  g: number;
  sub: string;
  cls: number[];
  blk: string[];
  h: number;
  pair?: number;
  join?: boolean;
  sheet: number;
  n: number;
  /** 근거로 적은 줄들 */
  ns: number[];
  every?: boolean;
  dash?: string;
}
const unitKeys = (x: { g: number; sub: string; cls: number[]; blk: string[] }): string[] => (x.blk.length ? x.blk : x.cls.map(String)).map((u) => `${x.g}|${x.sub}|${u}`);
const jobSig = (j: ITtJob): string => unitKeys(j).map((k) => `${k}|${j.h}|${pairsOf(j)}|${isJoin(j) ? j.cls.join('.') : ''}`).sort().join(' ');
const sigOf = (l: ITtJob[]): string => l.map(jobSig).join(' ').split(' ').sort().join(' ');
const who = (j: ITtJob): string => (isBlk(j) ? `${j.blk.join(', ')} 묶음` : `${rangeText(j.cls)}반`);
export const jobName = (j: ITtJob): string => `${j.g}학년 ${j.sub} ${who(j)}${isJoin(j) ? ' 합반' : ''} ${j.h}시간${isJoin(j) || (j.cls.length + j.blk.length < 2) ? '' : '씩'}`;
const union = (a: string[], b: string[]): string[] => a.concat(b.filter((x) => a.indexOf(x) < 0));

/** 수업에서 반(묶음) 일부를 떼어 낸다 */
function cut(jobs: ITtJob[], hit: (j: ITtJob) => boolean, units?: { cls: number[]; blk: string[] }): ITtJob[] {
  const out: ITtJob[] = [];
  jobs.forEach((j) => {
    if (!hit(j)) {
      out.push(j);
      return;
    }
    if (!units || (!units.cls.length && !units.blk.length)) return;
    const cls = j.cls.filter((c) => units.cls.indexOf(c) < 0);
    const blk = j.blk.filter((b) => units.blk.indexOf(b) < 0);
    if (cls.length === j.cls.length && blk.length === j.blk.length) out.push(j);
    else if (cls.length || blk.length) out.push({ ...j, cls, blk, ...(cls.length < 2 ? { join: undefined } : {}) });
  });
  return out;
}

/** 지금까지 고른 답. wish = 적은 말의 물음에, sheet = 자료의 물음에 */
export interface IAiSaid {
  wish: string[];
  sheet: string[];
}
/** AI가 물은 것에 답했을 때 다시 보낼 글과 남겨 둘 답.
 * 적은 말에서 나온 물음이면 적은 말에 답을 붙여 그 부분을 새로 받는다. 자료에서 나온 물음이면 적은 말은 두고 그 답만 묻되,
 * 자료에서 읽은 조건을 함께 적는다(그것이 없으면 앞뒤를 모르고 또 묻는다). chosen = 앱이 바로 넣은 답(함께 쓰는 곳의 과목) */
export function nextAsk(raw: IAiRaw, wish: string, said: IAiSaid, text: string, option: string, chosen: { text: string; option: string }[] = []): { text: string; keep: IAiRaw; over: boolean; said: IAiSaid } {
  const mine = (x: IAiGot): boolean => x.lines.some((l) => l.kind === '질문' && l.f[0] === text);
  const over = !raw.got.some((x) => x.sheet < 0 && !x.over && mine(x)) && raw.got.some(mine);
  const answer = `(${text} ${option})`;
  const drop = (l: IAiGot[]): IAiGot[] => l.map((x) => ({ ...x, lines: x.lines.filter((y) => !(y.kind === '질문' && y.f[0] === text)) }));
  if (!over) {
    // 적은 말의 줄을 새로 받으면 앱이 바로 넣은 답이 풀리므로 그것도 붙인다
    const asked = raw.got.filter((x) => x.sheet < 0 && !x.over).reduce((l: string[], x) => l.concat(x.lines.filter((y) => y.kind === '질문').map((y) => y.f[0])), []);
    const more = said.wish.concat(chosen.filter((x) => asked.some((q) => x.text === q || x.text.slice(-q.length - 2) === `: ${q}`)).map((x) => `(${x.text} ${x.option})`), answer);
    return { text: [wish.trim(), ...more].join('\n').trim(), keep: { ...raw, got: drop(raw.got.filter((x) => x.sheet >= 0 || x.over)), failed: raw.failed.filter((x) => x !== WISH), cut: (raw.cut || []).filter((x) => x !== WISH) }, over, said: { ...said, wish: more } };
  }
  // 적은 말로 바꾼 반 수가 있으면 그것으로 알려 준다
  const maxOf = (l: IAiLine): string[] => {
    const now = l.kind === '함께' ? raw.got.filter((x) => x.sheet < 0 && !x.over).reduce((a: string[], x) => a.concat(x.lines.filter((y) => y.kind === '함께' && y.f[0] === l.f[0] && !!numOf(y.f[2])).map((y) => y.f[2])), [])[0] : undefined;
    // 앱이 바로 넣은 과목도
    const own = l.kind === '함께' && none(l.f[1]) ? chosen.map((x) => x.option).filter((x) => x.indexOf(`${l.f[0].slice(0, 10)}: `) === 0)[0] : undefined;
    return l.f.slice(0, -1).map((x, i) => (now && i === 2 ? now : own && i === 1 ? own.slice(own.indexOf(': ') + 2) : x));
  };
  // 앞의 답으로 다시 정한 것은 그것만
  const keyOf = (y: IAiLine): string => (['함께', '정해진', '나옴', '규칙'].indexOf(y.kind) >= 0 ? `${y.kind}|${y.f[0]}` : '');
  const last: { [k: string]: number } = {};
  raw.got.forEach((x, n) => x.over && x.lines.forEach((y) => keyOf(y) && (last[keyOf(y)] = n)));
  const told = raw.got.reduce((l: string[], x, n) => (x.sheet >= 0 || x.over ? l.concat(x.lines.filter((y) => ['시수', '합계', '질문', '안됨', '?'].indexOf(y.kind) < 0 && (last[keyOf(y)] === undefined || last[keyOf(y)] === n)).map((y) => `${y.kind}|${maxOf(y).join('|')}`)) : l), []);
  const more = said.sheet.concat(answer);
  return {
    text: `${more.join('\n')}\n(시수표를 읽다가 나온 물음에 고른 답이다.${told.length ? ` 시수표에서 이미 읽은 조건: ${told.slice(0, 40).join(' / ')}.` : ''} 이 답으로 정해지거나 바뀌는 줄만 빠진 칸 없이 적고, 다른 조건은 다시 적지 않는다. 이미 읽은 조건에 더하는 답이면 앞에 있던 과목, 요일, 시간까지 모두 넣어 한 줄로 적는다)`,
    keep: { ...raw, got: drop(raw.got) },
    over,
    said: { ...said, sheet: more }
  };
}

/** 모은 답을 화면에 보일 것으로. answers가 바뀔 때마다 다시 부른다(코파일럿을 다시 부르지 않음) */
export function buildAi(d: ITtDraft, raw: IAiRaw, sheets: ITtSheet[], answers: AiAnswers = {}): IAiResult {
  const asks: IAiAsk[] = [];
  const cant: IAiResult['cant'] = [];
  const notes: string[] = [];
  const conds: IAiCond[] = [];
  const have = staffOf(d);
  /** 이름이 같은 분을 과목으로 가릴 때 볼 수업 */
  let pool = d.jobs;
  const addAsk = (a: IAiAsk): void => {
    if (!asks.some((x) => x.id === a.id)) asks.push(a);
  };
  /** '이바다(국)'은 '이바다(국어)'와 같은 분 */
  const nearOf = (list: string[], n: string): string | undefined => {
    // 번호로 가른 이름('이바다(1)'·'이바다(10)')은 비슷해도 다른 분
    const word = (x: string): boolean => /[^\d]/.test(tagOf(x));
    if (!word(n)) return undefined;
    const l = list.filter((x) => word(x) && base(x) === base(n) && (tagOf(x).indexOf(tagOf(n)) === 0 || tagOf(n).indexOf(tagOf(x)) === 0));
    return l.length === 1 ? l[0] : undefined;
  };
  /** 이름 → 시수에 있는 이름. 같은 이름이 둘이면 과목으로 가리고, 안 되면 묻는다 */
  const known = (list: string[], name: string, sub?: string, g?: number): { t?: string; wait?: boolean } => {
    const n = nameOf(name);
    if (list.indexOf(n) >= 0) return { t: n };
    const same = list.filter((x) => base(x) === base(n));
    const near = nearOf(list, n);
    if (near) return { t: near };
    if (same.length === 1 && (base(n) === n || same[0] === base(n))) return { t: same[0] };
    if (same.length > 1 && base(n) === n) {
      const own = sub ? same.filter((x) => pool.some((j) => j.t === x && j.sub === sub && (!g || j.g === g))) : [];
      // 아직 수업이 없는 분은 괄호에 적힌 과목으로
      const by = own.length || !sub ? own : same.filter((x) => x === `${base(x)}(${sub})`);
      if (by.length === 1) return { t: by[0] };
      const id = `name|${n}`;
      addAsk({ id, text: `‘${n}’ 선생님이 ${same.length === 2 ? '두' : same.length} 분입니다. 어느 분인가요?`, options: same });
      return answers[id] === undefined ? { wait: true } : { t: same[answers[id]] };
    }
    return {};
  };
  const lineAt = (sheet: number, n: number): ITtRow | undefined => (sheets[sheet] ? sheets[sheet].rows.find((r) => r.n === n) : undefined);
  const lineNo = (s: string | undefined): number => lineNos(s)[0] || 0;
  const srcOf = (sheet: number, s: string | undefined): string => (sheet < 0 ? (none(s) ? '적은 내용' : `“${String(s).replace(/^["“'‘]|["”'’]$/g, '')}”`) : `${sheetName(sheets[sheet])}${lineNo(s) ? ` ${lineNo(s)}번째 줄` : ''}`);

  // ---- 1. 자료에서 읽은 시수
  const hours: IHour[] = [];
  const sums: { [t: string]: number[] } = {};
  const cited: { [k: string]: boolean } = {};
  /** 못 읽은 줄: 선생님별로 어느 수업인지 */
  const broken: { [t: string]: { g: number; sub: string }[] } = {};
  let hiddenName = false;
  // 자료에 '가온(국)'과 '가온(수)'처럼 이름이 같은 분이 따로 있으면 하나로 합치지 않는다
  const twins: { [b: string]: string[] } = {};
  raw.got.forEach(({ sheet, lines }) => sheet >= 0 && lines.forEach(({ kind, f }) => {
    const n = nameOf(f[0] || '');
    if (kind === '시수' && base(n) !== n) twins[base(n)] = uniq((twins[base(n)] || []).concat(n));
  }));
  const inFile = (name: string, sub?: string, g?: number): { t?: string; wait?: boolean } => {
    const n = nameOf(name);
    const all = twins[base(n)] || [];
    const near = have.indexOf(n) < 0 ? nearOf(have, n) : undefined;
    // 자료에 그 이름도 따로 있거나, 자료의 두 이름이 한 분으로 이어지면 다른 분이다
    if (near) return { t: all.indexOf(near) >= 0 || all.filter((x) => nearOf(have, x) === near).length > 1 ? n : near };
    return all.length > 1 && base(n) !== n && have.indexOf(n) < 0 && have.filter((x) => base(x) === base(n)).length < 2 ? { t: n } : known(have, name, sub, g);
  };
  raw.got.forEach(({ sheet, lines }) => {
    if (sheet < 0) return;
    lines.forEach(({ kind, f }) => {
      const at = lineNos(f[f.length - 1]);
      at.forEach((n) => (cited[`${sheet}|${n}`] = true));
      if (/○{2}|\(가림\)/.test(f[0] || '')) {
        hiddenName = true;
        return;
      }
      if (kind === '합계') {
        const h = numOf(f[1]);
        const t = inFile(f[0]).t || nameOf(f[0]);
        if (h) (sums[t] = sums[t] || []).push(h);
        return;
      }
      if (kind !== '시수') return;
      // 칸이 모자라면 맨 끝을 근거로 보고, 이어서와 합반은 적지 않은 것으로 본다
      const short = f.length < 8;
      const g = gradeOf(f[1]);
      const sub = subOf(f[2]);
      const u = unitsIn(g, f[3], d.classes[g]);
      const h = numOf(f[4]);
      if (none(f[0])) return;
      if (/○{2}/.test(f[2] || '')) hiddenName = true;
      if (/○{2}/.test(f[2] || '') || !g || !sub || !h || h > 15 || u.bad || (!u.cls.length && !u.blk.length)) {
        const t = inFile(f[0], sub, g).t || nameOf(f[0]);
        (broken[t] = broken[t] || []).push({ g, sub });
        return;
      }
      const w = inFile(f[0], sub, g);
      if (w.wait) return;
      const pair = short ? undefined : numOf(f[5]);
      const join = !short && isO(f[6]) && u.cls.length > 1;
      hours.push({ t: w.t || nameOf(f[0]), g, sub, cls: u.cls, blk: u.blk, h, ...(u.every ? { every: true } : {}), ...(u.dash ? { dash: u.dash } : {}), ...(pair ? { pair: Math.min(pair, Math.floor(h / 2), 5) } : {}), ...(join ? { join } : {}), sheet, n: at[0] || 0, ns: at });
    });
  });
  const lostOnly = Object.keys(broken).filter((t) => !hours.some((x) => x.t === t));
  if (lostOnly.length) notes.push(`학년이나 반, 시간을 알아보지 못해 넣지 못한 선생님이 있습니다: ${lostOnly.slice(0, 8).join(', ')}${lostOnly.length > 8 ? ` 외 ${lostOnly.length - 8}명` : ''}`);
  if (hiddenName) notes.push('학생 이름과 같아 가린 말이 있어 그 줄은 뺐습니다. 선생님이나 과목 이름이면 취소한 뒤 가린 이름을 눌러 풀고 다시 정리해 주세요.');
  /** 자료 가운데 못 읽은 부분이 있음 */
  const holes = raw.failed.concat(raw.cut || []).some((x) => x !== WISH);

  const teachers: IAiTeacher[] = [];
  const names = hours.map((x) => x.t).filter((t, i, l) => l.indexOf(t) === i);
  const grades = hours.map((x) => x.g).filter((g, i, l) => l.indexOf(g) === i);
  const squash = (s: string): string => s.replace(/\s/g, '');
  // 머리글이나 제목에 '국어(4)', '3학점'처럼 시간이 적힌 표
  const headText = sheets.map((s) => `${s.file} ${s.part} ${headOf(s.rows).concat(s.rows.filter(isHead)).map((r) => r.cells.map((c) => c.text).join(' ')).join(' ')}`);
  const inHead = (sheet: number, h: number): boolean => new RegExp(`[(\\[]\\s*${h}\\s*(?:시간|학점|단위|h)?\\s*[)\\]]|(?<!\\d)${h}\\s*(?:시간|학점|단위)`).test(headText[sheet]);
  const cols = sheets.map((s) => nameCol(s.rows));
  /** 그 줄의 이름 칸(비었으면 바로 위에 적힌 이름) */
  const nameAt = (sheet: number, n: number): string => {
    const c = cols[sheet];
    if (c.at < 0 || !lineAt(sheet, n)) return '';
    const row = sheets[sheet].rows.filter((r, i) => i > c.at && r.n <= n && has(r, c.c)).pop();
    return row ? squash(row.cells.find((x) => x.c === c.c)!.text) : '';
  };
  const textOf = sheets.map((s) => squash(s.rows.map((r) => r.cells.map((c) => c.text).join(' ')).join(' ')));
  names.forEach((t) => {
    const mine = hours.filter((x) => x.t === t);
    const doubts: string[] = [];
    const doubt = (s: string): void => {
      if (doubts.indexOf(s) < 0) doubts.push(s);
    };
    if (mine.some((x) => textOf[x.sheet].indexOf(base(t)) < 0)) doubt('자료에서 이 이름을 찾지 못함');
    const alike = have.indexOf(t) < 0 ? have.filter((x) => base(x) === base(t)) : [];
    if (alike.length) doubt(`이미 있는 ${alike.slice(0, 3).join(', ')} 선생님과 다른 분인지`);
    if (mine.some((x) => sheets[x.sheet].ocr)) doubt('사진에서 읽은 글자');
    if (broken[t]) doubt(`못 읽은 줄이 ${broken[t].length}개 있음`);
    if (mine.some((x) => x.every)) doubt('반이 ‘전체’로만 적혀 있음');
    // '1-5'가 1학년 5반인지 1~5반인지: 자료에 그렇게 적혀 있고 학년 칸이 따로 없을 때만 묻는다
    mine.filter((x) => {
      const cells = x.ns.reduce((a: string[], n) => a.concat((lineAt(x.sheet, n) || { cells: [] }).cells.map((c) => squash(c.text))), []);
      const byGrade = headOf(sheets[x.sheet].rows).some((r) => r.cells.length > 1 && r.cells.some((c) => squash(c.text) === '학년'));
      return x.dash && !byGrade && cells.concat(squash(headText[x.sheet])).some((c) => c.indexOf(x.dash!) >= 0);
    }).forEach((x) => doubt(`‘${x.dash}’${josa(x.dash!, '이', '가')} ${rangeText(x.cls)}반이 맞는지`));
    mine.forEach((x) => {
      const at = x.n ? nameAt(x.sheet, x.n) : '';
      if (at && at.indexOf(base(t)) < 0 && /^[가-힣]{2,5}(?:\(.*\))?$/.test(at) && !lineAt(x.sheet, x.n)!.cells.some((c) => squash(c.text).indexOf(base(t)) >= 0)) doubt(`${x.n}번째 줄은 ${at} 선생님의 줄로 보임`);
    });
    // 같은 반의 같은 과목이 두 번: 자료마다 시간이 다르면 묻고, 같으면 하나만
    const seen: { [k: string]: IHour } = {};
    const jobs: ITtJob[] = [];
    const add = (x: IHour): void => {
      const like = !x.join && jobs.find((j) => j.g === x.g && j.sub === x.sub && j.h === x.h && !j.join && isBlk(j) === !!x.blk.length && (j.pair || 0) === (x.pair || 0));
      if (like) {
        like.cls = like.cls.concat(x.cls).sort((a, b) => a - b);
        like.blk = like.blk.concat(x.blk).sort();
      } else jobs.push({ id: newJobId(), t, sub: x.sub, g: x.g, cls: x.cls.slice(), blk: x.blk.slice(), h: x.h, ...(x.pair ? { pair: x.pair } : {}), ...(x.join ? { join: true } : {}) });
    };
    /** 두 줄이 다른 표에 있음(선생님별 표와 반별 표를 한 파일에 함께 적은 것) */
    const apart = (x: IHour, y: IHour): boolean => sheets[x.sheet].rows.some((r) => r.n > Math.min(x.n!, y.n!) && r.n < Math.max(x.n!, y.n!) && isHead(r));
    const clash: { [k: string]: { x: IHour; y: IHour } } = {};
    mine.forEach((x) => unitKeys(x).forEach((k) => {
      if (!seen[k]) seen[k] = x;
      else if (seen[k].h === x.h && seen[k].sheet === x.sheet && x.n && seen[k].n && seen[k].n !== x.n && !apart(x, seen[k])) doubt(`${x.g}학년 ${x.sub}${josa(x.sub, '이', '가')} 같은 반에 두 번 적혀 있음`);
      else if (seen[k].h !== x.h && !clash[`${x.g}|${x.sub}`]) clash[`${x.g}|${x.sub}`] = { x: seen[k], y: x };
    }));
    Object.keys(clash).forEach((k) => {
      const { x, y } = clash[k];
      if (x.sheet === y.sheet) {
        doubt(`${x.g}학년 ${x.sub}${josa(x.sub, '이', '가')} 같은 반에 두 번 적혀 있음`);
        return;
      }
      const id = `h|${t}|${k}`;
      addAsk({ id, text: `${t} 선생님 ${x.g}학년 ${x.sub} 시간이 자료마다 다릅니다.`, options: [`${x.h}시간 (${shortFile(sheets[x.sheet].file)})`, `${y.h}시간 (${shortFile(sheets[y.sheet].file)})`] });
      if (answers[id] === undefined) doubt('시간이 자료마다 다름');
    });
    const used: { [k: string]: boolean } = {};
    mine.forEach((x) => {
      const c = clash[`${x.g}|${x.sub}`];
      const pick = c && c.x.sheet !== c.y.sheet ? answers[`h|${t}|${x.g}|${x.sub}`] : undefined;
      if (c && pick !== undefined && x.sheet !== (pick ? c.y : c.x).sheet) return;
      const left = (x.blk.length ? x.blk : x.cls.map(String)).filter((u) => !used[`${x.g}|${x.sub}|${u}`]);
      left.forEach((u) => (used[`${x.g}|${x.sub}|${u}`] = true));
      if (!left.length) return;
      add({ ...x, cls: x.cls.filter((u) => left.indexOf(String(u)) >= 0), blk: x.blk.filter((u) => left.indexOf(u) >= 0) });
      const at = x.ns.map((n) => lineAt(x.sheet, n)).filter((r): r is ITtRow => !!r);
      const units = x.cls.length + x.blk.length;
      const seenIn = (h: number): number => at.reduce((a, r) => a + r.cells.filter((q) => new RegExp(`(?<!\\d)${h}(?!\\d)`).test(q.text)).length, 0);
      if (x.h > 8) doubt(`한 반에 한 주 ${x.h}시간이 맞는지`);
      if (at.length && !seenIn(x.h) && !(units > 1 && seenIn(x.h * units)) && !inHead(x.sheet, x.h)) doubt(`${x.n}번째 줄에 ${x.h}시간이 안 보임`);
      // 모든 반을 더한 시간을 한 반의 시간으로 적은 것
      const exact = (h: number): number => at.reduce((a, r) => a + r.cells.filter((q) => new RegExp(`^${h}(시간)?$`).test(q.text.trim())).length - (h === x.g && r.cells.some((q) => q.text.trim() === String(h)) ? 1 : 0), 0);
      if (!x.join && units > 1 && x.h % units === 0 && exact(x.h / units) >= units && exact(x.h) < units) doubt(`${x.h}시간은 반마다가 아니라 모두 더한 시간으로 보임`);
    });
    // 자료에 적히지 않은 것(이어서, 합반, 강의실)은 지금 있는 것을 잇는다
    const old = jobsOf(d, t);
    jobs.forEach((j) => {
      const was = old.find((o) => o.g === j.g && o.sub === j.sub && o.h === j.h && isBlk(o) === isBlk(j) && (isBlk(j) ? j.blk.join() === o.blk.join() : j.cls.join() === o.cls.join()));
      if (!was) {
        const over = old.filter((o) => o.g === j.g && o.sub === j.sub && o.h === j.h && (o.cls.some((c) => j.cls.indexOf(c) >= 0) || o.blk.some((c) => j.blk.indexOf(c) >= 0)));
        if (!j.pair && over.some((o) => pairsOf(o) > 0)) {
          if (over.every((o) => pairsOf(o) === pairsOf(over[0]))) j.pair = over[0].pair;
          else doubt(`${j.g}학년 ${j.sub}의 이어서가 지금 반마다 다름`);
        }
        if (isBlk(j)) {
          j.rooms = {};
          old.filter((o) => o.g === j.g && o.sub === j.sub && o.rooms).forEach((o) => j.blk.forEach((b) => o.rooms![b] && (j.rooms![b] = o.rooms![b])));
        }
        return;
      }
      j.id = was.id;
      if (!j.pair && was.pair) j.pair = was.pair;
      if (!j.join && was.join) j.join = true;
      if (was.rooms) j.rooms = was.rooms;
      if (was.parts) j.parts = was.parts;
    });
    // 합계를 견주는 것은 자료에서 읽은 수업끼리. 합계를 줄마다 적은 표도 있어 모두 더한 값도 맞는 것으로 본다
    const read = jobs.reduce((a, j) => a + hoursOfJob(j), 0);
    const total = sums[t] || [];
    const max = Math.max(...total, 0);
    // 합계에 창체·자율·동아리처럼 반 수업이 아닌 시간이 든 표
    const club = uniq(mine.map((x) => x.sheet)).reduce((sum: number[], q) => {
      const cs = headOf(sheets[q].rows).reduce((a: number[], r) => a.concat(r.cells.filter((c) => /^(창체|창의적|자율|동아리|학급활동|담임)/.test(squash(c.text)) && squash(c.text).length < 10).map((c) => c.c)), []);
      const ns = uniq(mine.filter((x) => x.sheet === q).reduce((a: number[], x) => a.concat(x.ns), []));
      const each = ns.map((n) => (lineAt(q, n) || { cells: [] }).cells.filter((c) => cs.indexOf(c.c) >= 0).reduce((b, c) => b + (Number(c.text) || 0), 0));
      // 합친 칸은 줄마다 같은 값이 되풀이되므로, 줄마다 더한 것과 한 번만 센 것을 모두 본다
      return [sum[0] + each.reduce((a, b) => a + b, 0), sum[1] + Math.max(0, ...each)];
    }, [0, 0]);
    const fits = max === read || club.some((c) => c > 0 && max === read + c) || total.reduce((a, x) => a + x, 0) === read;
    if (max && !fits) doubt(`자료의 합계는 ${max}시간인데 읽은 것은 ${read}시간`);
    if (max && fits) for (let i = doubts.length - 1; i >= 0; i--) if (/안 보임$|반이 맞는지$|적혀 있음$/.test(doubts[i])) doubts.splice(i, 1);
    // 자료가 다루지 않은 학년의 수업과, 못 읽은 줄의 수업은 그대로 둔다(1학년 시수표만 올렸을 때 2학년 수업이 사라지지 않게)
    const keep = (o: ITtJob): boolean => grades.indexOf(o.g) < 0 || (!jobs.some((j) => j.g === o.g && j.sub === o.sub) && (broken[t] || []).some((x) => (!x.g || x.g === o.g) && (!x.sub || x.sub === o.sub)));
    const next = jobs.concat(old.filter(keep));
    const tags: string[] = [];
    jobs.forEach((j) => {
      const was = old.filter((o) => o.g === j.g && o.sub === j.sub);
      if (!was.length) tags.push(old.length ? `${j.g}학년 ${j.sub} 새로 들어감` : '');
      else if (was[0].h !== j.h) tags.push(`${j.sub} ${was[0].h}시간에서 바뀜`);
      else if (sigOf(was) !== sigOf(jobs.filter((x) => x.g === j.g && x.sub === j.sub))) tags.push(`${j.g}학년 ${j.sub} 바뀜`);
    });
    const gone = old.filter((o) => !keep(o) && !jobs.some((j) => j.g === o.g && j.sub === o.sub));
    gone.forEach((o) => tags.push(`${o.g}학년 ${o.sub} 빠짐`));
    if (gone.length && holes) doubt('못 읽은 부분이 있어 정말 빠진 수업인지');
    const src = mine.map((x) => srcOf(x.sheet, String(x.n || ''))).filter((x, i, l) => l.indexOf(x) === i);
    teachers.push({
      id: `t|${t}`,
      t,
      jobs: next,
      state: !old.length ? 'new' : sigOf(old) === sigOf(next) ? 'same' : 'changed',
      tags: tags.filter((x, i, l) => !!x && l.indexOf(x) === i),
      doubts,
      src: `${src[0]}${src.length > 1 ? ` 외 ${src.length - 1}곳` : ''}`
    });
  });
  const miss = teachersOf(d).filter((t) => names.indexOf(t) < 0);
  if (names.length && miss.length) notes.push(`자료에 없는 선생님 ${miss.length}명은 지금 시수 그대로 둡니다: ${miss.slice(0, 6).join(', ')}${miss.length > 6 ? ` 외 ${miss.length - 6}명` : ''}`);
  // 숫자가 있는데 쓰지 않은 줄(코파일럿이 빠뜨린 선생님이 있는지)
  sheets.forEach((s, i) => {
    if (!hours.some((x) => x.sheet === i)) {
      // 다른 자료에서는 시수를 찾았는데 이름과 숫자가 있는 이 자료에서는 하나도 못 찾음
      const top = s.rows.filter(isHead).map((r) => r.cells.map((c) => squash(c.text)).join('|')).join('|');
      // 시수표처럼 생겼거나(머리글에 시수·단위, 또는 학년과 반), 시수표의 이어지는 쪽
      const like = /시수|시간|단위|학점/.test(top) || (/학년/.test(top) && /반|학급/.test(top)) || (!top && /쪽$/.test(s.part) && hours.some((x) => sheets[x.sheet].file === s.file));
      const said = raw.failed.concat(raw.cut || []).some((x) => x.indexOf(sheetName(s)) === 0);
      const many = s.rows.filter((r) => r.cells.length > 2 && r.cells.some((c) => /^\d{1,2}(시간)?$/.test(c.text))).length > 2;
      if (hours.length && like && many && !said && !raw.got.some((x) => x.sheet === i && x.lines.length)) notes.push(`${sheetName(s)}에서는 시수를 찾지 못했습니다. 빠진 선생님이 없는지 봐 주세요.`);
      return;
    }
    const lost = unused(s.rows, (n) => !!cited[`${i}|${n}`]);
    if (lost.length) notes.push(`${sheetName(s)}에서 쓰지 않은 줄이 있습니다. 빠진 선생님이 없는지 봐 주세요: ${lost.slice(0, 8).map((r) => r.n).join(', ')}${lost.length > 8 ? ` 외 ${lost.length - 8}줄` : '번째 줄'}`);
  });

  // ---- 2. 조건과 적은 말. 자료의 시수를 다 채운 모습에서 이름과 과목을 찾는다
  let full = putTeachers(d, teachers);
  /** 근거가 같은 모든 줄에서 그 종류만 */
  /** at = 몇 번째로 받은 답인지 */
  type IFound = { sheet: number; f: string[]; over?: boolean; at: number };
  const linesOf = (kind: string): IFound[] => raw.got.reduce((l: IFound[], x, at) => l.concat(x.lines.filter((y) => y.kind === kind).map((y) => ({ sheet: x.sheet, f: y.f, over: x.over, at }))), []);
  // 교시 수를 먼저 바꾼 모습에서 시간을 읽는다('금요일 6교시까지, 금 6교시는 회의')
  linesOf('교시').forEach(({ f }) => {
    const n = numOf(f[1]);
    if (n !== undefined && n <= 8 && !none(f[0])) daysIn(f[0]).forEach((q) => (full = withPeriods(full, q, n, true)));
  });
  pool = full.jobs;
  // 적은 말로 새로 넣는 선생님
  const fresh = uniq(linesOf('시수').filter((x) => x.sheet < 0 && !none(x.f[0])).filter((x) => {
    const w = known(staffOf(full), x.f[0], subOf(x.f[2]), gradeOf(x.f[1]));
    return !w.t && !w.wait;
  }).map((x) => nameOf(x.f[0])));
  const all = staffOf(full).concat(fresh);
  const subs = uniq(full.jobs.map((j) => j.sub).concat(linesOf('시수').filter((x) => x.sheet < 0).map((x) => subOf(x.f[2])))).filter((x) => !!x);
  const subLike = (s: string): string[] => (subs.indexOf(s) >= 0 ? [s] : subs.filter((x) => x.indexOf(s) === 0 || (s.length > 1 && s.indexOf(x) === 0 && x.length > 1)));
  const cond = (c: Omit<IAiCond, 'id'>): void => {
    // 번호가 아니라 글로 가려야 물음에 답해 목록이 달라져도 체크가 그대로 남는다
    const id = `c|${c.label}|${c.text}`;
    if (conds.some((x) => x.id === id)) return;
    conds.push({ ...c, id });
    if (c.label === '시수' || c.label === '빼기') full = c.apply(full);
  };
  /** 한 종류가 여러 줄로 와도 선생님이나 이름마다 한 번만 */
  const once: { [k: string]: boolean } = {};
  const first = (k: string): boolean => !once[k] && (once[k] = true);
  const lostText = (x: { lost: string }): { doubt?: string } => (x.lost ? { doubt: `${x.lost}는 없는 교시라 뺐습니다` } : {});
  /** 왜 못 읽었는지: 없는 교시인지, 시각으로 적었는지, 모르는 말인지 */
  const whenWhy = (t: string | undefined): string =>
    /\d\s*:\s*\d|\d\s*시(?!간)/.test(tidy(t)) ? '몇 시가 아니라 몇 교시인지 적어 주세요.' : whenOf({ ...full, periods: [9, 9, 9, 9, 9] }, t) ? `‘${t}’에는 없는 교시입니다(${DAYS.map((x, q) => `${x} ${full.periods[q]}`).join(', ')}교시까지).` : `‘${t || ''}’${josa(t || '', '이', '가')} 언제인지 알아보지 못했습니다.`;
  /** 그 시간에 지금 있는 다른 정해진 수업(같은 답에서 새로 정하는 것은 빼고) */
  const fixedNames = linesOf('정해진').map((x) => String(x.f[0]).replace(/\s/g, '').slice(0, 10));
  /** 그 이름을 그 학년에서 새로 정하는 줄이 있는가 */
  const resets = (name: string, grade: number): boolean => linesOf('정해진').some((x, i) => fixedNames[i] === name && ((l) => !!l && (!l.length || l.indexOf(grade) >= 0))(gradesIn(x.f[2])) && !!whenOf(full, x.f[1]));
  const overlap = (at: string[], gs: number[], name: string): string[] => uniq(d.fixed.filter((q) => q.name !== name && at.indexOf(slotKey(q.day, q.period)) >= 0 && q.grades.some((x) => gs.indexOf(x) >= 0 && !resets(q.name, x))).map((q) => `${DAYS[q.day]} ${q.period}교시 ${q.name}`));
  /** 그 학년의 그 시간에 있던 정해진 수업을 비운다 */
  const clearAt = (x: ITtDraft, at: string[], gs: number[]): ITtDraft['fixed'] => x.fixed.map((q) => (at.indexOf(slotKey(q.day, q.period)) >= 0 ? { ...q, grades: q.grades.filter((y) => gs.indexOf(y) < 0) } : q)).filter((q) => q.grades.length > 0);
  /** 옮기기(빼기 + 시수)에서 한쪽만 들어가지 않게 */
  const weak: { g: number; sub: string; t: string }[] = [];
  const drops: { id: string; g: number; sub: string }[] = [];
  const takes: { id: string; job: ITtJob }[] = [];
  const also = (c: IAiCond | undefined, s: string): void => {
    if (c) c.doubt = c.doubt ? `${c.doubt}, ${s}` : s;
  };
  const newbie = (t: string): { doubt?: string } => (fresh.indexOf(t) >= 0 ? { doubt: '시수에 없던 선생님' } : {});
  const setNo = (t: string, slots: string[]) => (x: ITtDraft): ITtDraft => ({ ...x, no: { ...x.no, [t]: union(x.no[t] || [], slots) } });
  // 시수를 고치는 말을 먼저 넣은 모습에서 나머지(이어서, 합반, 조건)를 본다
  const early = (k: string): boolean => k === '시수' || k === '빼기';
  raw.got.forEach(({ sheet, lines, over }, at0) =>
    lines.filter((x) => early(x.kind)).concat(lines.filter((x) => !early(x.kind))).forEach(function take({ kind, f }: IAiLine): void {
      if (sheet >= 0 && (kind === '시수' || kind === '합계' || kind === '빼기')) return;
      const src = srcOf(sheet, f[f.length - 1]);
      const fail = (why: string): void => {
        // 물음에 답해 다시 정한 것이면 자료의 줄을 못 읽었다고 알리지 않는다
        if (sheet >= 0 && linesOf(kind).some((x) => x.over && x.f[0] === f[0])) return;
        const text = sheet < 0 && !none(f[f.length - 1]) ? String(f[f.length - 1]) : (sheet < 0 ? f : f.slice(0, -1)).filter((x) => !none(x)).join(' ');
        if (!cant.some((x) => x.text === text && x.why === why)) cant.push({ text, why });
      };
      /** 선생님 칸. 못 찾으면 까닭을 적고 undefined */
      const teacher = (s: string, sub?: string, g?: number): string | undefined => {
        const w = known(all, s, sub, g);
        if (!w.t && !w.wait) fail(`시수에 ‘${nameOf(s)}’ 선생님이 없습니다.`);
        return w.t;
      };
      const g = (s: string | undefined): string => (gradeOf(s) ? `${gradeOf(s)}학년 ` : '');
      /** 과목 칸을 하나씩. '체육, 스포'처럼 여럿이면 나누고, '·'는 그대로가 과목 이름이 아닐 때만 나눈다 */
      const each = (s: string | undefined): string[] => {
        if (subs.indexOf(subOf(s)) >= 0) return [String(s)];
        return String(s || '').split(/[,;/]/).reduce((a: string[], x) => a.concat(/·/.test(x) && subs.indexOf(subOf(x)) < 0 ? x.split('·') : [x]), []).map((x) => x.trim()).filter((x) => !!x);
      };
      const subsLike = (s: string | undefined): string[] => each(s).reduce((a: string[], x) => union(a, subLike(subOf(x))), []);
      /** 고를 것의 글('통합과학과 물리학 모두')에 든 과목들. 과목이 아닌 말이 남으면 알 수 없는 것으로 */
      const subsSaid = (t: string): { subs: string[]; every?: boolean } | undefined => {
        let left = t.replace(/\s/g, '');
        const found: string[] = [];
        subs.slice().sort((a, b) => b.length - a.length).forEach((x) => {
          if (left.indexOf(x) < 0) return;
          found.push(x);
          left = left.split(x).join('/');
        });
        const every = /^(둘|셋|넷|위의?|과목)?(다|모두|전부|전체)$/.test(left.replace(/[/,;·+&()]/g, ''));
        if (!found.length) return every ? { subs: [], every } : undefined;
        return left.replace(/[/,;·+&()]|과목|수업|만|모두|전부|둘다|셋다|함께|그리고|하고|이랑|랑|와|과|및/g, '') ? undefined : { subs: subs.filter((x) => found.indexOf(x) >= 0) };
      };
      /** 과목을 안 적은 '함께 쓰는 곳'을 두고 AI가 물은 말. 고를 것이 모두 과목이면 다시 묻지 않고 앱이 바로 넣고(picks), 아니면 그 물음 그대로 둔다 */
      type IRoomAsk = { text: string; options: string[]; picks?: string[][] };
      /** 물음에 그 곳 이름이 있는지. '지구과학실'을 묻는 말을 '과학실'의 것으로 보지 않게 더 긴 이름은 지우고 본다 */
      const names = (text: string, name: string): boolean => {
        const n = name.replace(/\s/g, '');
        const longer = linesOf('함께').map((x) => String(x.f[0]).slice(0, 10).replace(/\s/g, '')).filter((x) => x.length > n.length && x.indexOf(n) >= 0);
        return longer.reduce((t, x) => t.split(x).join('/'), text.replace(/\s/g, '')).indexOf(n) >= 0;
      };
      const roomAsks = (name: string): IRoomAsk[] =>
        linesOf('질문').map((x) => ({ text: String(x.f[0]), options: optionsOf(x.f[1], 40) })).filter((x) => x.options.length > 1 && !/이어|연강|연속|몇\s*(번|반|개|시간|교시|명)/.test(x.text) && names(x.text, name) && x.options.some((y) => !!subsSaid(y)));
      const roomAsk = (name: string): IRoomAsk | undefined => {
        const q = roomAsks(name)[0];
        if (!q) return undefined;
        const said = q.options.map(subsSaid);
        if (said.some((x) => !x)) return q;
        const everySub = said.reduce((a: string[], x) => union(a, x!.subs), []);
        // '모두'가 다른 보기보다 넓지 않으면 무엇이 모두인지 알 수 없다
        if (said.some((x) => x!.every) && (!everySub.length || said.some((x) => !x!.every && x!.subs.length === everySub.length))) return q;
        const picks = said.map((x) => (x!.every ? everySub : x!.subs));
        // 과목을 하나씩만 적어 왔으면 모두 함께 쓰는 것도 고를 수 있게
        return picks.some((x) => x.length === everySub.length) ? { ...q, picks } : { text: q.text, options: q.options.concat('모두'), picks: picks.concat([everySub]) };
      };
      /** 여러 과목 가운데 시수에 없는 것을 하나씩 알려 준다 */
      const noSub = (s: string | undefined, gs: number[], t?: string): void => {
        const l = each(s);
        l.filter((x) => !full.jobs.some((j) => subLike(subOf(x)).indexOf(j.sub) >= 0 && (!gs.length || gs.indexOf(j.g) >= 0) && (!t || j.t === t))).forEach((x) => fail(`${t ? `${t} 선생님의 ` : ''}시수에 ${gs.length ? `${rangeText(gs)}학년 ` : ''}${x} 수업이 없습니다.`));
      };
      /** 이기는 차례: 자료 0, 적은 말 1, 물음에 고른 답은 나중 것일수록 큼 */
      const rankOf = (x: { sheet: number; over?: boolean; at: number }): number => (x.over ? 2 + x.at : x.sheet < 0 ? 1 : 0);
      /** 한 함께 쓰는 곳을 적은 줄들을 모은 것. 반 수는 물음에 고른 답, 적은 말, 자료의 차례로 따른다.
       * base = 자료나 답에 적힌 과목(답이 있으면 답만), said = 적은 말로 더한 과목 */
      const roomOf = (name: string): { max?: number; top: number; base: string[]; said: string[]; q?: ReturnType<typeof roomAsk>; had?: ITtDraft['rooms'][0] } => {
        const l = linesOf('함께').filter((x) => String(x.f[0]).slice(0, 10) === name);
        const top = Math.max(-1, ...l.filter((x) => !!numOf(x.f[2])).map(rankOf));
        const m = l.filter((x) => !!numOf(x.f[2]) && rankOf(x) === top)[0];
        const max = m && numOf(m.f[2]);
        const subsOf = (rank: number): string[] => l.filter((x) => rankOf(x) === rank && !none(x.f[1]) && (rank !== top || (numOf(x.f[2]) || max) === max)).reduce((a: string[], x) => union(a, subsLike(x.f[1])), []);
        const chosen = subsOf(Math.max(2, ...l.filter((x) => x.over && !none(x.f[1])).map(rankOf)));
        return { max, top, base: chosen.length ? chosen : subsOf(0), said: subsOf(1), q: roomAsk(name), had: full.rooms.find((r) => r.name === name) };
      };
      /** 자료를 읽다가 나온 물음에 답해 같은 것을 다시 정했으면 자료의 것 대신 쓴다. 적은 말은 더하는 것일 수 있어 그대로 합친다 */
      const newest = (l: IFound[]): number => Math.max(-1, ...l.filter((x) => x.over).map((x) => x.at));
      const latest = (l: IFound[]): IFound[] => (newest(l) >= 0 ? l.filter((x) => (x.over ? x.at === newest(l) : x.sheet < 0)) : l);
      const overruled = (l: IFound[]): boolean => (sheet >= 0 ? newest(l) >= 0 : !!over && at0 < newest(l));
      switch (kind) {
        case '못함':
        case '나옴':
        case '풀기': {
          const w = whenOf(full, f[1]);
          if (!w) return fail(whenWhy(f[1]));
          if (everyone(f[0])) {
            if (kind !== '못함' || w.at.length > 10) return fail('모든 선생님께 한꺼번에 정하려면 조건의 교시 수나 정해진 수업에서 넣어 주세요.');
            const gs = gradesOf(full);
            const over = overlap(w.at, gs, '비움');
            const doubt = [w.lost ? lostText(w).doubt! : '', over.length ? `지금 있는 ${over.join(', ')}${josa(over[over.length - 1], '이', '가')} 빠집니다` : ''].filter((x) => !!x).join(', ');
            cond({ label: '정해진 수업', text: `비움, ${slotsText(full, w.at)}(모든 반)`, src, at: w.at, ...(doubt ? { doubt } : {}), apply: (x) => ({ ...x, fixed: clearAt(x, w.at, gs).concat(w.at.map((s) => ({ name: '비움', day: slotOf(s).d, period: slotOf(s).p, grades: gs }))) }) });
            return;
          }
          // 이름이 여럿이면 하나씩
          const many = known(all, f[0]).t || known(all, f[0]).wait ? [f[0]] : split(f[0]);
          many.forEach((one) => {
            const t = teacher(one);
            if (!t) return;
            const old = full.no[t] || [];
            if (kind === '풀기') {
              const off = old.filter((s) => w.at.indexOf(s) >= 0);
              if (!off.length) notes.push(`${t} 선생님 ${slotsText(full, w.at)}는 이미 비어 있어 수업이 들어갈 수 있습니다.`);
              else cond({ label: '못 하는 시간 풀기', text: `${t} 선생님, ${slotsText(full, off)}에 수업해도 됨`, src, apply: (x) => ({ ...x, no: { ...x.no, [t]: (x.no[t] || []).filter((s) => w.at.indexOf(s) < 0) } }) });
              return;
            }
            if (kind === '못함') {
              if (!w.at.some((s) => old.indexOf(s) < 0)) notes.push(`${t} 선생님 ${slotsText(full, w.at)}는 이미 못 하는 시간입니다.`);
              else cond({ label: '못 하는 시간', text: `${t} 선생님, ${slotsText(full, w.at)}`, src, at: w.at, ...newbie(t), apply: setNo(t, w.at) });
              return;
            }
            // 나오는 시간은 그 선생님의 줄을 모두 모은 뒤 나머지를 막는다. 나오는 시간이 하나도 안 남으면 예전에 막은 것은 푼다
            const mine = linesOf('나옴').filter((x) => (known(all, x.f[0]).t ? [x.f[0]] : split(x.f[0])).some((n) => known(all, n).t === t) && !!(readWhen(full, x.f[1]) || []).length);
            if (overruled(mine) || !first(`나옴|${t}`)) return;
            const come = latest(mine).reduce((a: string[], x) => union(a, readWhen(full, x.f[1]) || []), []);
            const rest = allSlots(full).filter((s) => come.indexOf(s) < 0);
            const keep = come.some((s) => old.indexOf(s) < 0) ? old.filter((s) => come.indexOf(s) >= 0) : [];
            const no = union(rest, keep);
            if (no.length === old.length && no.every((s) => old.indexOf(s) >= 0)) notes.push(`${t} 선생님은 이미 그 시간에만 나오는 것으로 되어 있습니다.`);
            else cond({ label: '못 하는 시간', text: `${t} 선생님, ${slotsText(full, allSlots(full).filter((s) => come.indexOf(s) >= 0))}에만 나옴`, src, ...newbie(t), apply: (x) => ({ ...x, no: { ...x.no, [t]: union(no, (x.no[t] || []).filter((s) => old.indexOf(s) < 0)) } }) });
          });
          return;
        }
        case '피하기': {
          const w = whenOf(full, f[2]);
          if (!w) return fail(whenWhy(f[2]));
          const at = w.at;
          const gs = gradesIn(f[0]);
          if (!gs) return fail(`‘${f[0]}’${josa(f[0], '이', '가')} 몇 학년인지 알아보지 못했습니다.`);
          const ss = subsLike(f[1]);
          const js = full.jobs.filter((j) => ss.indexOf(j.sub) >= 0 && (!gs.length || gs.indexOf(j.g) >= 0));
          noSub(f[1], gs);
          if (!js.length) return;
          // 반 수업은 그 과목만 피하게 한다
          js.filter((j) => !isBlk(j)).map((j) => `${j.g}|${j.sub}`).filter((x, i, l) => l.indexOf(x) === i).forEach((x) => {
            const gg = Number(x.charAt(0));
            const sub = x.slice(2);
            cond({
              label: '과목이 피할 시간',
              text: `${gg}학년 ${sub}, ${slotsText(full, at)}`,
              src,
              at,
              ...(none(f[1]) ? { doubt: '어느 과목인지 적혀 있지 않습니다' } : {}),
              apply: (y) => {
                const same = (a: { g: number; sub: string }): boolean => a.g === gg && a.sub === sub;
                const was = (y.avoid || []).find(same);
                return { ...y, avoid: (y.avoid || []).filter((a) => !same(a)).concat({ g: gg, sub, slots: union(was ? was.slots : [], at) }) };
              }
            });
          });
          // 선택과목은 묶음이 통째로 움직이므로 맡은 선생님의 못 하는 시간으로 넣는다
          js.filter(isBlk).map((j) => j.t).filter((t, i, l) => l.indexOf(t) === i).forEach((t) => {
            const other = jobsOf(full, t).filter((j) => js.indexOf(j) < 0).map((j) => `${j.g}학년 ${j.sub}`).filter((x, i, l) => l.indexOf(x) === i);
            cond({ label: '못 하는 시간', text: `${t} 선생님, ${slotsText(full, at)}`, src, ...(other.length ? { doubt: `${other.join(', ')} 수업도 그 시간에 못 들어갑니다` } : {}), apply: setNo(t, at) });
          });
          return;
        }
        case '이어서': {
          const gs = gradesIn(f[0]);
          if (!gs) return fail(`‘${f[0]}’${josa(f[0], '이', '가')} 몇 학년인지 알아보지 못했습니다.`);
          const ss = subsLike(f[1]);
          const free = none(f[2]) || everyone(f[2]);
          const t = free ? undefined : teacher(f[2], ss[0], gs[0]);
          if (!free && !t) return;
          if ((sheet >= 0 || over) && linesOf('이어서').some((x) => x.over) && overruled(linesOf('이어서').filter((x) => String(gradesIn(x.f[0])) === String(gs) && subsLike(x.f[1]).join() === ss.join() && (none(x.f[2]) || everyone(x.f[2]) || (!!t && known(all, x.f[2], ss[0], gs[0]).t === t))))) return;
          const hit = (j: ITtJob): boolean => ss.indexOf(j.sub) >= 0 && (!gs.length || gs.indexOf(j.g) >= 0) && (!t || j.t === t);
          const js = full.jobs.filter(hit);
          noSub(f[1], gs, t);
          if (!js.length) return;
          const n = f.length < 5 ? undefined : numOf(f[3]);
          if (n !== 0 && js.every((j) => j.h < 2)) return fail(`${f[1]}${josa(f[1], '은', '는')} 한 주 1시간이라 이어서 할 수 없습니다.`);
          const pair = (j: ITtJob): number => (n === undefined ? Math.floor(j.h / 2) : Math.min(n, Math.floor(j.h / 2), 5));
          const k = js.map(pair).filter((x, i, l) => l.indexOf(x) === i);
          cond({
            label: '이어서',
            text: `${gs.length ? `${rangeText(gs)}학년 ` : ''}${ss.join('·')}${t ? `(${t})` : ''}, ${n === 0 ? '이어서 하지 않음' : `일주일에 ${k.length > 1 ? `${Math.min(...k)}~${Math.max(...k)}` : k[0]}번 두 시간 이어서`}${n !== 0 && js.some(isBlk) ? '. 같은 묶음의 다른 과목도 함께 이어짐' : ''}`,
            src,
            ...(none(f[1]) && !t ? { doubt: '어느 과목인지 적혀 있지 않습니다' } : {}),
            apply: (x) => ({ ...x, jobs: x.jobs.map((j) => (hit(j) && (n === 0 || j.h > 1) ? { ...j, pair: pair(j) || undefined } : j)) })
          });
          return;
        }
        case '합반': {
          // '1·2, 3·4'처럼 묶음이 여럿이면 하나씩
          const packs = String(f[3] || '').split(/[,;/]/).map((x) => x.trim()).filter((x) => !!x);
          if (packs.length > 1 && packs.every((x) => /[·+&~]|[^-]-[^-]/.test(x)) && !packs.every((x) => new RegExp(`^${gradeOf(f[0])}-\\d{1,2}(반)?$`).test(tidy(x)))) {
            packs.forEach((x) => take({ kind, f: [f[0], f[1], f[2], x].concat(f.slice(4)) }));
            return;
          }
          const gg = gradeOf(f[0]);
          const ss = subLike(subOf(f[1]));
          const t0 = none(f[2]) ? undefined : teacher(f[2], subOf(f[1]), gg);
          if (!none(f[2]) && !t0) return;
          const u = unitsIn(gg, f[3], full.classes[gg]);
          if (u.bad || u.blk.length) return fail(`‘${f[3]}’${josa(f[3], '이', '가')} 어느 반인지 알아보지 못했습니다.`);
          const cls = u.every ? [] : u.cls;
          const js = full.jobs.filter((j) => !isBlk(j) && ss.indexOf(j.sub) >= 0 && (!gg || j.g === gg) && (!t0 || j.t === t0) && (!cls.length || cls.some((c) => j.cls.indexOf(c) >= 0)));
          if (!js.length) return fail(`시수에 ${g(f[0])}${f[1]} 수업이 없습니다.`);
          const j0 = js[0];
          if (js.length > 1 && js.some((j) => j.t !== j0.t || j.g !== j0.g || j.sub !== j0.sub || j.h !== j0.h)) return fail('그 반들을 맡은 선생님이나 시간이 달라 하나로 묶지 못했습니다. 선생님 이름을 함께 적어 주세요.');
          const want = cls.length ? cls : js.reduce((a: number[], j) => a.concat(j.cls), []).sort((a, b) => a - b);
          if (want.length < 2) return fail('합반은 두 반부터 됩니다.');
          if (want.some((c) => !js.some((j) => j.cls.indexOf(c) >= 0))) return fail(`${j0.t} 선생님이 맡지 않은 반이 있습니다.`);
          cond({
            label: '합반',
            text: `${j0.g}학년 ${j0.sub} ${rangeText(want)}반을 한꺼번에(${j0.t})`,
            src,
            apply: (x) => {
              const same = (j: ITtJob): boolean => j.t === j0.t && j.g === j0.g && j.sub === j0.sub && !isBlk(j);
              const from = x.jobs.find((j) => same(j) && want.some((c) => j.cls.indexOf(c) >= 0));
              if (!from) return x;
              return { ...x, jobs: cut(x.jobs, same, { cls: want, blk: [] }).concat({ ...from, id: newJobId(), cls: want, join: true }) };
            }
          });
          return;
        }
        case '함께': {
          const name = String(f[0]).slice(0, 10);
          const { max, base: listed, said, q, had, top } = roomOf(name);
          if (!none(f[1])) noSub(f[1], []);
          if (!max || none(f[0])) return fail('같은 시간에 몇 개 반까지인지 알아보지 못했습니다.');
          if (numOf(f[2]) && numOf(f[2]) !== max && rankOf({ sheet, over, at: at0 }) === top) return fail(`‘${name}’에 같은 과목이 이미 있어 한 곳만 넣었습니다.`);
          let ss = union(listed, said);
          // 어느 과목이 쓰는지 안 적힌 것을 모든 과목으로 보지 않는다. 자료나 답에 과목이 적힌 줄이 있으면 그 과목으로, 없으면 묻는다
          if (none(f[1]) && !listed.length) {
            if (rankOf({ sheet, over, at: at0 }) === 1 && said.length) return;
            if (!q && !had && !said.length) {
              const text = `${name}${josa(name, '은', '는')} 같은 시간에 ${max}개 반까지`;
              if (!cant.some((x) => x.text === text)) cant.push({ text, why: '어느 과목이 쓰는지 적혀 있지 않습니다. ‘2. 조건’의 함께 쓰는 곳에서 과목을 골라 넣어 주세요.' });
              return;
            }
            if (q && q.picks) {
              // 고를 것이 달라지면 앞서 고른 번호가 다른 과목을 가리키지 않게 글까지 넣어 가린다
              const id = `room|${name}|${q.options.join(';')}`;
              // 한 물음이 두 곳을 함께 물었으면 어느 곳인지 붙인다
              const two = uniq(linesOf('함께').filter((x) => none(x.f[1])).map((x) => String(x.f[0]).slice(0, 10))).some((x) => x !== name && (roomAsk(x) || { text: '' }).text === q.text);
              addAsk({ id, text: `${two ? `${name}: ` : ''}${q.text}`, options: q.options, says: q.picks.map((x) => `${name}: ${x.join(', ')}`) });
              if (answers[id] !== undefined && q.picks[answers[id]]) ss = union(q.picks[answers[id]], said);
            } else if (!q && had) ss = union(had.subs, said);
            // 과목으로 바로 풀 수 없는 물음은 아래 '질문'에서 그대로 묻고 다시 읽는다
          }
          if (!ss.length || !first(`함께|${name}|${max}`)) return;
          // 한 과목은 한 곳에만 둘 수 있어, 이미 다른 곳에 있는 과목이면 그곳의 수를 바꾼다
          const own = full.rooms.find((r) => r.name === name);
          const near = own ? undefined : full.rooms.find((r) => r.subs.some((s) => ss.indexOf(s) >= 0));
          const place = near ? near.name : name;
          if (!first(`함께|${place}`)) return fail(`‘${place}’에 같은 과목이 이미 있어 한 곳만 넣었습니다.`);
          const now = own || near;
          if (now && now.max === max && ss.every((x) => now.subs.indexOf(x) >= 0)) {
            notes.push(`${now.name}(${now.subs.join(', ')})은 이미 같은 시간에 ${max}개 반까지입니다.`);
            return;
          }
          cond({
            label: '함께 쓰는 곳',
            text: `${place}(${union(now ? now.subs : [], ss).join(', ')}), 같은 시간에 ${max}개 반까지`,
            src,
            ...(near && near.subs.some((x) => ss.indexOf(x) < 0) ? { doubt: `이 과목은 지금 ‘${near.name}’에 ${near.max}개 반까지로 들어 있어 그곳을 바꿉니다` } : {}),
            apply: (x) => {
              const i = x.rooms.findIndex((r) => r.name === place);
              if (i < 0) return { ...x, rooms: x.rooms.concat({ name: place, subs: ss, max }) };
              return { ...x, rooms: x.rooms.map((r, k) => (k === i ? { ...r, max, subs: union(r.subs, ss) } : r)) };
            }
          });
          return;
        }
        case '정해진': {
          const w = whenOf(full, f[1]);
          const gradesHere = (x: string | undefined): number[] => {
            const l = gradesIn(x);
            return !l ? [] : l.length ? l : gradesOf(full);
          };
          const gs = gradesHere(f[2]);
          if (none(f[0]) || !w) return fail('언제 하는 수업인지 알아보지 못했습니다.');
          if (!gs.length) return fail('학년마다 모든 반이 함께 하는 수업만 정해 둘 수 있습니다.');
          const name = f[0].replace(/\s/g, '').slice(0, 10);
          // 같은 이름이 여러 줄이면 시간을 모은다
          const k = `정해진|${name}|${gs.join()}`;
          const mine = linesOf('정해진').filter((x) => String(x.f[0]).replace(/\s/g, '').slice(0, 10) === name && gradesHere(x.f[2]).join() === gs.join() && !!whenOf(full, x.f[1]));
          // 답으로 학년을 좁혔으면(모든 학년 → 1·2학년) 자료의 것은 뺀다
          const narrow = sheet >= 0 && linesOf('정해진').some((x) => x.over && String(x.f[0]).replace(/\s/g, '').slice(0, 10) === name && !!whenOf(full, x.f[1]) && gradesHere(x.f[2]).length > 0 && gradesHere(x.f[2]).every((y) => gs.indexOf(y) >= 0));
          if ((name !== '비움' && (narrow || overruled(mine))) || !first(k)) return;
          const at = (name === '비움' ? mine : latest(mine)).reduce((a: string[], x) => union(a, readWhen(full, x.f[1]) || []), []);
          if (at.length > (/\d|직전|직후|첫|마지막/.test(f[1]) ? 10 : 4)) return fail('시간이 정해진 수업은 요일과 교시를 함께 적어 주세요.');
          // '비움'은 여러 군데일 수 있어 더하기만 한다
          const more = name === '비움';
          const was = more ? [] : uniq(full.fixed.filter((q) => q.name === name && q.grades.some((x) => gs.indexOf(x) >= 0)).map((q) => slotKey(q.day, q.period))).filter((x) => at.indexOf(x) < 0);
          const over = overlap(at, gs, name);
          const doubt = [w.lost ? lostText(w).doubt! : '', over.length ? `지금 있는 ${over.join(', ')}${josa(over[over.length - 1], '이', '가')} 빠집니다` : ''].filter((x) => !!x).join(', ');
          cond({
            label: '정해진 수업',
            text: `${name}, ${slotsText(full, at)}(${gs.length === gradesOf(full).length ? '모든 반' : `${rangeText(gs)}학년`})${was.length ? `. 지금 있는 ${slotsText(full, was)}는 빠짐` : ''}`,
            src,
            at,
            ...(doubt ? { doubt } : {}),
            // 다른 학년의 것은 그대로 두고 이 학년만 바꾼다
            apply: (x) => ({
              ...x,
              fixed: clearAt({ ...x, fixed: x.fixed.map((q) => (q.name === name && !more ? { ...q, grades: q.grades.filter((y) => gs.indexOf(y) < 0) } : q)).filter((q) => q.grades.length > 0) }, at, gs).concat(at.map((s) => ({ name, day: slotOf(s).d, period: slotOf(s).p, grades: gs })))
            })
          });
          return;
        }
        case '규칙': {
          const w = String(f[0]).replace(/\s/g, '');
          if (linesOf('규칙').some((x) => x.over && (!over || x.at > at0) && String(x.f[0]).replace(/\s/g, '') === w && (w === '하루한번' || !!numOf(x.f[1])))) return;
          const n = numOf(f[1]);
          if (/^하루(에)?최대$|^연속최대$/.test(w)) {
            if (!n || n > 7) return fail('몇 시간인지 알아보지 못했습니다.');
            const day = w !== '연속최대';
            cond({ label: '지킬 것', text: `모든 선생님, ${day ? '하루에' : '쉬지 않고'} 많아도 ${n}시간`, src, apply: (x) => ({ ...x, rules: { ...x.rules, ...(day ? { maxDay: n } : { maxRun: n }) } }) });
          } else if (w === '하루한번') {
            const off = /끔|꺼|끄|아니|해제|허용|off/i.test(f[1] || '');
            if (!off && !/켬|켜|예|on|네/i.test(f[1] || '')) return fail('켤지 끌지 알아보지 못했습니다.');
            const once = !off;
            cond({ label: '지킬 것', text: once ? '한 반에 같은 과목은 하루 한 번만' : '한 반에 같은 과목을 하루 두 번 해도 됨', src, apply: (x) => ({ ...x, rules: { ...x.rules, once } }) });
          } else fail('정할 수 없는 규칙입니다.');
          return;
        }
        case '교시': {
          const n = numOf(f[1]);
          const qs = none(f[0]) ? [] : daysIn(f[0]);
          if (n === undefined || n > 8 || !qs.length) return fail('무슨 요일이 몇 교시까지인지 알아보지 못했습니다.');
          // 줄이려는 말에 늘어나는 요일이 섞이거나, 있던 정해진 수업이 빠지면 확인을 받는다
          const up = qs.filter((q) => n > d.periods[q]);
          const off = uniq(d.fixed.filter((q) => qs.indexOf(q.day) >= 0 && q.period > n && q.grades.some((x) => !resets(q.name, x))).map((q) => `${DAYS[q.day]} ${q.period}교시 ${q.name}`));
          const warn = [up.length && qs.some((q) => n < d.periods[q]) ? `${up.map((q) => `${DAYS[q]}요일은 ${d.periods[q]}교시에서`).join(', ')} 늘어납니다` : '', off.length ? `지금 있는 ${off.join(', ')}${josa(off[off.length - 1], '이', '가')} 빠집니다` : ''].filter((x) => !!x);
          cond({ label: '교시 수', ...(warn.length ? { doubt: warn.join(', ') } : {}), text: `${qs.length === 5 ? '매일' : `${qs.map((q) => DAYS[q]).join('·')}요일`} ${n}교시까지`, src, apply: (x) => qs.reduce((y, q) => withPeriods(y, q, n, true), x) });
          return;
        }
        case '시수': {
          const gg = gradeOf(f[1]);
          const sub = subOf(f[2]);
          const w = known(all, f[0], sub, gg);
          if (w.wait) {
            weak.push({ g: gg, sub, t: nameOf(f[0]) });
            return;
          }
          const t = w.t || nameOf(f[0]);
          const bad = (why: string): void => {
            // 자료에 없는 과목 이름이면 무엇을 넘겨받는지 알 수 없어 그 학년의 빼기를 모두 멈춘다
            weak.push({ g: gg, sub: d.jobs.some((j) => j.g === gg && j.sub === sub) ? sub : '', t });
            fail(why);
          };
          const u = unitsIn(gg, f[3], full.classes[gg]);
          if (u.bad) return bad(`‘${f[3]}’${josa(f[3], '이', '가')} 어느 반인지 알아보지 못했습니다.`);
          const mine = full.jobs.filter((j) => j.t === t && (!gg || j.g === gg) && (!sub || j.sub === sub));
          const real = u.cls.length || u.blk.length ? u : undefined;
          // 옮기는 수업이면 시간을 적지 않아도 빼는 선생님의 시간을 잇는다
          const from = linesOf('빼기').map((x) => known(all, x.f[0], sub, gg).t);
          const share = (j: ITtJob): boolean => !!real && (j.cls.some((c) => real.cls.indexOf(c) >= 0) || j.blk.some((b) => real.blk.indexOf(b) >= 0));
          const given = d.jobs.concat(full.jobs).find((j) => from.indexOf(j.t) >= 0 && j.t !== t && j.g === gg && j.sub === sub && share(j));
          const h = numOf(f[4]) || (!mine.some(share) && given ? given.h : undefined);
          if (none(f[0]) || (!mine.length && (!gg || !sub || !h || !real))) return bad('어느 선생님의 어느 수업인지 알아보지 못했습니다. 선생님, 학년, 과목, 반, 시간을 함께 적어 주세요.');
          const j0 = mine[0];
          if (!real && !h) return bad('몇 시간인지 알아보지 못했습니다.');
          if (!real && mine.some((j) => j.g !== j0.g || j.sub !== j0.sub)) return bad('어느 수업인지 하나로 정하지 못했습니다. 학년과 과목을 함께 적어 주세요.');
          const job: ITtJob = {
            id: newJobId(),
            t,
            g: gg || j0.g,
            sub: sub || j0.sub,
            h: h || j0.h,
            cls: real ? real.cls : [],
            blk: real ? real.blk : []
          };
          const pair = f.length < 8 ? undefined : numOf(f[5]);
          if (pair) job.pair = Math.min(pair, Math.floor(job.h / 2), 5);
          if (f.length >= 8 && isO(f[6]) && job.cls.length > 1) job.join = true;
          if (job.h > 15) return bad('한 주 시간은 15시간까지 넣을 수 있습니다.');
          const same = (j: ITtJob): boolean => j.t === t && j.g === job.g && j.sub === job.sub;
          const doubts = [all.indexOf(t) < 0 || fresh.indexOf(t) >= 0 ? '시수에 없던 선생님' : '', u.dash ? `‘${u.dash}’${josa(u.dash, '이', '가')} ${rangeText(u.cls)}반이 맞는지` : ''].filter((x) => !!x);
          if (doubts.length && !job.cls.length) weak.push({ g: job.g, sub: job.sub, t });
          const text = real ? jobName(job) : `${job.g}학년 ${job.sub} ${j0.h}시간 → ${job.h}시간`;
          if (job.cls.length) takes.push({ id: `c|시수|${t} 선생님, ${text}`, job });
          cond({
            label: '시수',
            text: `${t} 선생님, ${text}`,
            src,
            ...(doubts.length ? { doubt: doubts.join(', ') } : {}),
            apply: (x) => {
              if (!real) return { ...x, jobs: x.jobs.map((j) => (same(j) ? { ...j, h: job.h, parts: undefined, ...(pair ? { pair: job.pair } : {}) } : j)) };
              const was = x.jobs.find(same);
              // 반이 그대로면 같은 수업으로 이어서, 짠 시간표의 자리가 남게 한다
              const twin = x.jobs.find((j) => same(j) && j.cls.join() === job.cls.join() && j.blk.join() === job.blk.join());
              const classes = { ...x.classes };
              job.cls.forEach((c) => (classes[job.g] = Math.max(classes[job.g] || 0, c)));
              return { ...x, classes, jobs: cut(x.jobs, same, real).concat({ ...job, ...(twin ? { id: twin.id } : {}), ...(twin && twin.join && job.h === twin.h ? { join: true } : {}), ...(was && was.pair && !job.pair ? { pair: was.pair } : {}), ...(isBlk(job) ? { rooms: (was && was.rooms) || {} } : {}) }) };
            }
          });
          return;
        }
        case '빼기': {
          // 다시 물은 답이 앞의 줄을 되풀이하면 한 번만
          if (!first(`빼기|${f.slice(0, 4).join('|')}`)) return;
          const gg = gradeOf(f[1]);
          const sub = subOf(f[2]);
          const t = teacher(f[0], sub, gg);
          if (!t) return;
          const u: IUnits = everyone(f[3]) ? { cls: [], blk: [] } : unitsIn(gg, f[3]);
          if (u.bad) return fail(`‘${f[3]}’${josa(f[3], '이', '가')} 어느 반인지 알아보지 못했습니다.`);
          const hit = (j: ITtJob): boolean => j.t === t && (!gg || j.g === gg) && (!sub || j.sub === sub);
          const js = full.jobs.filter((j) => hit(j) && ((!u.cls.length && !u.blk.length) || u.cls.some((c) => j.cls.indexOf(c) >= 0) || u.blk.some((b) => j.blk.indexOf(b) >= 0)));
          if (!js.length) return fail(`${t} 선생님이 맡은 그 수업을 찾지 못했습니다.`);
          const units = u.cls.length + u.blk.length > 0;
          /** 그 수업에서 실제로 빠지는 반만 */
          const part = (j: ITtJob): string => (units ? who({ ...j, cls: j.cls.filter((c) => u.cls.indexOf(c) >= 0), blk: j.blk.filter((c) => u.blk.indexOf(c) >= 0) }) : who(j));
          const text = `${t} 선생님, ${uniq(js.map((j) => `${j.g}학년 ${j.sub} ${part(j)}`)).join(', ')} 빼기`;
          drops.push({ id: `c|빼기|${text}`, g: gg, sub });
          cond({ label: '빼기', text, src, ...(u.dash ? { doubt: `‘${u.dash}’${josa(u.dash, '이', '가')} ${rangeText(u.cls)}반이 맞는지` } : {}), apply: (x) => ({ ...x, jobs: cut(x.jobs, hit, units ? u : undefined) }) });
          return;
        }
        case '질문': {
          const text = f[0];
          if (none(text)) return;
          const options = optionsOf(f[1]);
          // 함께 쓰는 곳의 과목을 묻는 것은 '함께'에서 바로 고르게 한다
          if (linesOf('함께').some((x) => none(x.f[1]) && !none(x.f[0]) && ((r) => !!r.max && !!r.q && roomAsks(String(x.f[0]).slice(0, 10)).some((y) => y.text === text) && (!!r.q.picks || r.base.length > 0))(roomOf(String(x.f[0]).slice(0, 10))))) return;
          // 자료의 합계는 앱이 견준다. 맞는 분의 합계를 다시 묻는 것은 군더더기
          if (sheet >= 0 && /합계|총계|시수\s*계|(?<![가-힣])계(?:는|가|와|에|\s*\d)/.test(text) && teachers.some((x) => sums[x.t] && !x.doubts.length && text.indexOf(base(x.t)) >= 0)) return;
          // 이름을 못 찾았다면서 고를 것을 안 적었으면 비슷한 이름을 붙인다
          if (options.length < 2) {
            const m = /(?<![가-힣])(?!어느|어떤|모든|다른|해당|담당)([가-힣]{2,4})[’'”"]?\s*(?:선생님|교사)/.exec(text);
            const lost = /목록에\s*없|찾지\s*못|없는\s*(이름|선생님)|어느\s*(선생님|분)|누구/.test(text);
            const twin = m && lost ? all.filter((x) => base(x) === m[1]) : [];
            const near = (twin.length > 1 ? twin : m && lost && !twin.length ? all.filter((x) => closeName(base(x), m[1])) : []).slice(0, 4);
            if (near.length) {
              addAsk({ id: `q|${text}`, text, options: near.length > 1 ? near : near.concat('이 부탁은 빼기'), again: true });
              return;
            }
          }
          if (options.length > 1) addAsk({ id: `q|${text}`, text, options, again: true });
          else cant.push({ text, why: '적은 내용에 더 자세히 적어 다시 정리해 주세요.' });
          return;
        }
        case '안됨':
          if (!none(f[0]) && !cant.some((x) => x.text === f[0])) cant.push({ text: f[0], why: none(f[1]) ? '이 화면에서는 정할 수 없습니다.' : f[1] });
          return;
        case '?':
          if (sheet < 0) fail('무엇을 바꾸는 말인지 알아보지 못했습니다. 조금 더 자세히 적어 주세요.');
          return;
        default:
      }
    })
  );
  // 늘린 교시에 넣는 것은 교시 수를 함께 넣어야 한다
  if (conds.some((x) => x.label === '교시 수' && x.doubt))
    conds.filter((x) => (x.at || []).some((s) => slotOf(s).p > d.periods[slotOf(s).d])).forEach((x) => also(x, '바뀐 교시 수와 함께 체크해야 들어갑니다'));
  // 받는 쪽의 줄을 못 읽었거나 누구인지 모르면 빼기도 멈춘다
  drops.forEach((x) => {
    const l = uniq(weak.filter((y) => (!x.g || !y.g || x.g === y.g) && (!x.sub || !y.sub || x.sub === y.sub)).map((y) => y.t));
    if (l.length) also(conds.find((y) => y.id === x.id), `${l.join(', ')} 선생님의 시수와 함께 넣어야 수업이 사라지지 않습니다`);
  });
  // 체크된 것만 넣었을 때 한 반에 두 분이 되거나(예전보다 늘거나) 맡은 분이 사라지면 그것도 확인을 받는다.
  // 하나를 끄면 다른 것이 어긋날 수 있어 더 끌 것이 없을 때까지 되풀이한다(통합과학처럼 원래 여러 분이 나눠 맡는 반은 그대로)
  const begin = putTeachers(d, teachers.filter((x) => x.state !== 'same' && !x.doubts.length));
  const whole = putTeachers(d, teachers);
  const heads = (x: ITtDraft, j: ITtJob, c: number): string[] => uniq(x.jobs.filter((q) => q.g === j.g && q.sub === j.sub && q.cls.indexOf(c) >= 0).map((q) => q.t));
  for (let more = takes.length + drops.length > 0; more; ) {
    more = false;
    const on = conds.filter((x) => !x.doubt && (x.label === '시수' || x.label === '빼기')).reduce((x, c) => c.apply(x), begin);
    takes.forEach(({ id, job }) => {
      const c = conds.find((x) => x.id === id);
      if (!c || c.doubt) return;
      const over = job.cls.filter((n) => heads(on, job, n).length > Math.max(1, heads(whole, job, n).length));
      if (!over.length) return;
      also(c, `그 반은 지금 ${uniq(over.reduce((a: string[], n) => a.concat(heads(on, job, n)), [])).filter((t) => t !== job.t).join(', ')} 선생님도 맡고 있어 두 분이 됩니다`);
      more = true;
    });
    drops.forEach(({ id }) => {
      const c = conds.find((x) => x.id === id);
      if (!c || c.doubt) return;
      const after = c.apply(whole);
      const lost = whole.jobs.reduce((a: string[], j) => a.concat(...j.cls.filter((n) => !heads(on, j, n).length && heads(full, j, n).length > 0 && !heads(after, j, n).length).map((n) => heads(full, j, n))), []);
      if (!lost.length) return;
      also(c, `${uniq(lost).join(', ')} 선생님의 시수와 함께 넣어야 수업이 사라지지 않습니다`);
      more = true;
    });
  }
  // 그대로 체크해도 아무 일도 하지 않는 조건: 체크가 꺼진 선생님의 수업에만 걸리거나, 이미 그렇게 되어 있음
  let now = putTeachers(d, teachers.filter((x) => x.state !== 'same' && !x.doubts.length));
  let every = putTeachers(d, teachers);
  /** 순서나 나눠 적은 모양이 아니라 뜻으로 견준다 */
  const still = (x: ITtDraft): string =>
    JSON.stringify([x.classes, x.periods, x.rules, x.rooms, teachersOf(x).map((t) => [t, sigOf(jobsOf(x, t))]), Object.keys(x.no).sort().map((t) => [t, x.no[t].slice().sort()]), (x.avoid || []).map((v) => `${v.g}${v.sub}${v.slots.slice().sort().join()}`).sort(), x.fixed.reduce((l: string[], v) => l.concat(v.grades.map((k) => `${v.name}|${v.day}|${v.period}|${k}`)), []).sort()]);
  conds.forEach((x) => {
    const [next, wide] = [x.apply(now), x.apply(every)];
    const there = staffOf(now);
    const lone = Object.keys(next.no).some((t) => next.no[t] !== now.no[t] && there.indexOf(t) < 0);
    if (!x.doubt) {
      if (still(wide) === still(every)) x.doubt = '지금도 그렇게 되어 있습니다';
      else if (lone || still(next) === still(now)) x.doubt = '위에서 체크하지 않은 선생님의 수업이라, 그 선생님도 함께 체크해야 들어갑니다';
      else now = next;
    }
    every = wide;
  });
  (raw.cut || []).forEach((x) => notes.push(`${x}은 답이 끝까지 오지 않았을 수 있습니다. 빠진 것이 없는지 봐 주세요.`));
  if (raw.why) notes.unshift(`도중에 멈춰 온 데까지만 보여 드립니다. ${raw.why}`);
  raw.failed.forEach((x) => notes.push(`${x}은 읽지 못했습니다. 그 부분만 다시 올리거나 직접 넣어 주세요.`));
  return { teachers, conds, asks, cant, notes };
}

/** 자료의 시수를 넣은 초안(그 선생님들의 수업을 바꿔 끼움) */
export function putTeachers(d: ITtDraft, l: IAiTeacher[]): ITtDraft {
  if (!l.length) return d;
  const classes = { ...d.classes };
  l.forEach((x) => x.jobs.forEach((j) => j.cls.forEach((c) => (classes[j.g] = Math.max(classes[j.g] || 0, c)))));
  const jobs = d.jobs.filter((j) => !l.some((x) => x.t === j.t)).concat(l.reduce((a: ITtJob[], x) => a.concat(x.jobs), []));
  return { ...d, classes, jobs };
}

/** 처음부터 체크해 둘 것: 확인이 필요한 것과 이미 같은 것은 뺀다 */
export function aiDefaults(r: IAiResult): { [id: string]: boolean } {
  const on: { [id: string]: boolean } = {};
  r.teachers.forEach((x) => (on[x.id] = x.state !== 'same' && !x.doubts.length));
  r.conds.forEach((x) => (on[x.id] = !x.doubt));
  return on;
}

/** 체크한 것만 넣은 초안. 조건만 바뀌면 짠 시간표는 남겨 둔다(다시 짜면 들어감) */
export function applyAi(d: ITtDraft, r: IAiResult, on: { [id: string]: boolean }): ITtDraft {
  const ts = r.teachers.filter((x) => on[x.id] && x.state !== 'same');
  let next = putTeachers(d, ts);
  r.conds.filter((x) => on[x.id]).forEach((x) => (next = x.apply(next)));
  next = { ...next, jobs: next.jobs.slice(), ...(ts.length ? { plan: undefined } : {}) };
  sortJobs(next);
  return next;
}
