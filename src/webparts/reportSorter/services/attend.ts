import { KR_HOLIDAYS } from './holidays';
import { fitEnd } from './dates';
import { isTestEnv } from './env';
import { cleanCellText, dayLabel, weekdayIndex } from './myClass';

/**
 * 우리 반 › 출결 서류·알림(사용자 요청 2026-12-25): 결석·조퇴·지각·결과를 한 번 넣으면 학교 양식이 채워지고,
 * 기록이 남고, 그 시간 수업 선생님께 알릴 준비가 된다. 여기에는 화면과 상관없는 규칙과 기록 줄만 둔다.
 * 기록은 건강 정보가 들 수 있어 담임·관리자만 여는 반 파일('학생 상세 {학년}-{반}.xlsx')의 '출결' 시트에만 두고, 편의 기능 API로 내보내지 않는다.
 */
/**
 * 운영에 열었는가. false면 테스트 주소에서만 보인다(운영은 예전 '출결·학적 알림' 그대로, 관리대장 직인도 없음).
 * 선생님이 테스트 주소에서 써 보고 운영에 올리라고 하시면 true로 바꾼다
 */
export const ATTEND_LIVE: boolean = true;
export const attendOpen = (): boolean => ATTEND_LIVE || isTestEnv();

/** 나이스에서 월별 출결현황 엑셀을 받는 메뉴(사용자가 알려 준 순서 2026-12-27) */
export const NEIS_PATH = ['나이스', '학급담임', '출결현황및통계', '학급별출결현황', '월별 출결현황', '엑셀다운로드'];

export type AttendCode = '질병' | '출석인정' | '미인정' | '기타';
export type AttendWhat = '결석' | '조퇴' | '지각' | '결과';
export const ATTEND_CODES: AttendCode[] = ['질병', '출석인정', '미인정', '기타'];
export const ATTEND_WHATS: AttendWhat[] = ['결석', '조퇴', '지각', '결과'];

/** 질병 신고서 '첨부 서류' 칸(양식의 글과 같게) */
export const SICK_PROOFS: { key: string; form: string }[] = [
  { key: '처방전', form: '처방전' },
  { key: '진료확인서', form: '진료확인서' },
  { key: '의사소견서', form: '의사소견서' },
  { key: '진단서', form: '진단서' },
  { key: '약봉투', form: '약제비 계산서가 인쇄된 약봉투' },
  { key: '보호자 의견서', form: '보호자 의견서' },
  { key: '기타', form: '기타' }
];
/** 질병 신고서 '확인 방법' 칸 */
export const SICK_HOWS: { key: string; form: string }[] = [
  { key: '전화', form: '전화' },
  { key: 'SNS', form: 'SNS' },
  { key: '내교', form: '보호자 내교' },
  { key: '가정방문', form: '가정방문' },
  { key: '기타', form: '기타' }
];
/** 출석인정 사유 단추: 누르면 채워지고 고칠 수 있다 */
export const EXCUSED_REASONS: { key: string; reason: string; proof: string }[] = [
  { key: '감염병', reason: '감염병으로 등교 중지', proof: '진료확인서' },
  { key: '경조사', reason: '경조사 참석', proof: '' },
  { key: '대회 참가', reason: '대회 참가', proof: '' },
  { key: '교외체험학습', reason: '학교장 허가 교외체험학습', proof: '교외체험학습 신청서, 보고서' },
  { key: '직접 쓰기', reason: '', proof: '' }
];

/** 출결 한 건 */
export interface IAttend {
  key: string;
  id: string;
  name: string;
  code: AttendCode;
  what: AttendWhat;
  from: string;
  /** 결석만. 나머지는 from과 같다 */
  to: string;
  /** 결석 날수 */
  days: number;
  /** 지각 = 이 교시까지, 조퇴 = 이 교시부터. 0이면 수업은 빠지지 않고 지각은 조회만, 조퇴는 종례만(나이스 엑셀에서 온 것). -1이면 아직 모름(고르기 전에는 저장하지 않음) */
  p: number;
  /** 결과: 빠진 교시들 */
  periods: number[];
  reason: string;
  /** 질병: 첨부 서류 칸에 표시할 것(SICK_PROOFS의 key) */
  proofs: string[];
  /** 질병은 '기타' 괄호 안, 출석인정은 증빙 서류 칸 글 */
  proofText: string;
  hows: string[];
  howText: string;
  /** 보호자와 확인한 날 */
  seen: string;
  /** 신고서에 적는 날 */
  wrote: string;
  /** 증빙 서류를 받았는지 */
  got: boolean;
  /** 안내를 보낸 선생님 수 */
  told: number;
  /** 처음 적은 날 */
  at: string;
  /** 한 서류에 함께 넣은 건들의 묶음(한 건이면 없음) */
  group?: string;
}

export type AttendDoc = 'sick' | 'excused';
/** 앱이 채우는 서류. 미인정·기타는 학교 서식이 없어 기록과 안내만 */
export const docOf = (code: AttendCode): AttendDoc | undefined => (code === '질병' ? 'sick' : code === '출석인정' ? 'excused' : undefined);
export const DOC_NAME: { [k in AttendDoc]: string } = { sick: '질병 신고서', excused: '출석인정 신고서' };

const WHAT_OBJ: { [k in AttendWhat]: string } = { 결석: '결석을', 조퇴: '조퇴를', 지각: '지각을', 결과: '결과를' };
/** 신고서에 적는 순서 */
export const FORM_WHATS: AttendWhat[] = ['결석', '지각', '조퇴', '결과'];
/** 여러 건에 든 종류(신고서 순서) */
export const whatsOf = (l: Pick<IAttend, 'what'>[]): AttendWhat[] => FORM_WHATS.filter((w) => l.some((a) => a.what === w));
/** '지각, 조퇴를' */
export const whatObj = (l: Pick<IAttend, 'what'>[]): string => {
  const w = whatsOf(l);
  return w.slice(0, -1).concat(WHAT_OBJ[w[w.length - 1]] as AttendWhat).join(', ');
};
export const byDate = (l: IAttend[]): IAttend[] => l.slice().sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : FORM_WHATS.indexOf(a.what) - FORM_WHATS.indexOf(b.what)));

/** from~to의 평일에서 공휴일을 뺀 날. 방학·재량휴업일은 앱이 몰라 화면에서 날수를 고칠 수 있다 */
export function schoolDays(from: string, to: string): string[] {
  const out: string[] = [];
  const end = fitEnd(from, to);
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(from);
  if (!m) return out;
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  for (let i = 0; i < 400; i++) {
    const d = new Date(+m[1], +m[2] - 1, +m[3] + i);
    const k = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    if (k > end) break;
    const w = weekdayIndex(k);
    if (w >= 0 && w < 5 && !KR_HOLIDAYS[k]) out.push(k);
  }
  return out;
}

/** 건들의 첫날·마지막 날 */
export const firstDayOf = (l: Pick<IAttend, 'from'>[]): string => l.reduce((d, x) => (x.from < d ? x.from : d), l[0].from);
export const lastDayOf = (l: Pick<IAttend, 'from' | 'to'>[]): string => l.reduce((d, x) => (fitEnd(x.from, x.to) > d ? fitEnd(x.from, x.to) : d), l[0].from);
/** 신고서 날짜 기본값: 돌아온 뒤 쓰면 오늘, 미리 쓰면 마지막 날 */
export const wroteOf = (to: string, today: string): string => (today > to ? today : to);
/** 보호자와 확인한 날 기본값: 빠진 동안이면 오늘, 지났으면 빠진 첫날 */
export const seenOf = (from: string, to: string, today: string): string => (today < from ? today : today > to ? from : today);

/** 진단서가 필요한 날수(양식 참고 사항 4: 결석 3일 이상과 지필고사 기간 결석은 의사소견서 또는 진단서 첨부) */
export const DOCTOR_DAYS = 3;
export const needsDoctor = (a: Pick<IAttend, 'code' | 'what' | 'days'>): boolean => a.code === '질병' && a.what === '결석' && a.days >= DOCTOR_DAYS;
export const hasDoctor = (a: Pick<IAttend, 'proofs'>): boolean => a.proofs.indexOf('의사소견서') >= 0 || a.proofs.indexOf('진단서') >= 0;
/** 지필고사 기간은 앱이 확실히 알 수 없어 날짜를 짐작하지 않고 규칙만 알린다 */
export function doctorNote(a: Pick<IAttend, 'code' | 'what' | 'days' | 'proofs'>): { level: 'need' | 'ok' | 'tip'; text: string } | undefined {
  if (a.code !== '질병' || a.what !== '결석') return undefined;
  if (needsDoctor(a))
    return hasDoctor(a)
      ? { level: 'ok', text: `${DOCTOR_DAYS}일 이상 결석이라 의사소견서나 진단서가 필요합니다. 첨부 서류에 골라 두셨습니다.` }
      : { level: 'need', text: `질병 결석이 ${DOCTOR_DAYS}일 이상이면 의사소견서나 진단서가 꼭 필요합니다. 학생에게 알려 주세요.` };
  return hasDoctor(a) ? undefined : { level: 'tip', text: '지필고사 기간의 질병 결석은 하루라도 의사소견서나 진단서가 필요합니다.' };
}

/** 여러 건일 때: 한 건이라도 3일 이상이면 그 안내, 나눠 적은 결석을 더해 3일 이상이면 이어진 결석인지 보라고 알린다 */
export function doctorNoteOf(l: IAttend[]): { level: 'need' | 'ok' | 'tip'; text: string } | undefined {
  const off = l.filter((a) => a.what === '결석');
  const one = off.filter(needsDoctor)[0] || off[0];
  const note = one && doctorNote(one);
  const sum = off.reduce((n, a) => n + a.days, 0);
  if (note && note.level === 'tip' && sum >= DOCTOR_DAYS) return { level: 'tip', text: `결석을 모두 더하면 ${sum}일입니다. 이어진 결석이 ${DOCTOR_DAYS}일 이상이거나 지필고사 기간이면 의사소견서나 진단서가 필요합니다.` };
  return note;
}

/** 수업 선생님께 알릴 교시(지각 = 그 교시까지, 결과 = 고른 교시) */
export const missedPeriods = (a: Pick<IAttend, 'what' | 'p' | 'periods'>): number[] =>
  a.what === '지각' ? Array.from({ length: a.p }, (_, i) => i + 1) : a.what === '결과' ? a.periods.slice().sort((x, y) => x - y) : [];

/** 교시가 아니라 조회만 늦었거나 종례만 빠졌으면 그 이름(p가 0) */
export const edgeName = (a: Pick<IAttend, 'what' | 'p'>): string => (a.p || (a.what !== '지각' && a.what !== '조퇴') ? '' : a.what === '지각' ? '조회' : '종례');
const pText = (a: Pick<IAttend, 'what' | 'p'>, tail: string): string => (edgeName(a) ? `${edgeName(a)}만` : a.p < 0 ? '교시 모름' : `${a.p}교시${tail}`);
/** 기록 표의 '교시·날수' */
export const spanText = (a: Pick<IAttend, 'what' | 'p' | 'periods' | 'days'>): string =>
  a.what === '결석' ? `${a.days}일` : a.what === '조퇴' ? pText(a, '부터') : a.what === '지각' ? pText(a, '까지') : `${missedPeriods(a).join('·')}교시`;
export const whenText = (a: Pick<IAttend, 'from' | 'to'>): string => (a.to && a.to !== a.from ? `${dayLabel(a.from)}~${dayLabel(a.to)}` : dayLabel(a.from));

/** 증빙 상태(기록 표). 미인정·기타는 없음 */
export function proofState(a: IAttend): { text: string; level: 'ok' | 'warn' | 'need' } | undefined {
  if (!docOf(a.code)) return undefined;
  if (a.got) return { text: '다 받음', level: 'ok' };
  if (needsDoctor(a) && !hasDoctor(a)) return { text: '소견서나 진단서 필요', level: 'need' };
  return { text: '받을 서류 있음', level: 'warn' };
}

/** 넣은 것이 모자라면 그 까닭 */
export function attendProblem(a: IAttend): string | undefined {
  if (!a.id || !a.name) return '학생을 골라 주세요.';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(a.from) || weekdayIndex(a.from) === -1 && new Date(`${a.from}T00:00:00`).getDay() !== 0) return '날짜를 확인해 주세요.';
  if (a.what === '결석' && !(a.days >= 1)) return '결석한 날이 하루도 없습니다. 날짜나 날수를 확인해 주세요.';
  if ((a.what === '결과' && !a.periods.length) || ((a.what === '지각' || a.what === '조퇴') && a.p < 0)) return '빠진 교시를 골라 주세요.';
  return undefined;
}

/** 한 서류에 넣을 여러 건 가운데 모자라거나 겹치는 것이 있으면 그 까닭과 그 자리 */
export function attendProblems(l: IAttend[]): { at: number; text: string } | undefined {
  for (let i = 0; i < l.length; i++) {
    const t = attendProblem(l[i]);
    if (t) return { at: i, text: l.length > 1 && l[i].id ? `${i + 1}번째 건: ${t}` : t };
    for (let j = 0; j < i; j++) {
      const [a, b] = [l[j], l[i]];
      if (a.from > b.to || b.from > a.to) continue;
      if (a.what === '결석' || b.what === '결석') return { at: i, text: `${i + 1}번째 건이 결석한 날과 겹칩니다. 날짜를 확인해 주세요.` };
      if (a.what === b.what) return { at: i, text: `${dayLabel(b.from)} ${b.what}이(가) 두 번 들어 있습니다. 날짜를 고치거나 하나를 빼 주세요.` };
    }
  }
  return undefined;
}

// ---------------------------------------------------------------- 기록 줄('출결' 시트)

export const ATTEND_SHEET = '출결';
const HEAD = ['기록번호', '날짜', '끝 날', '학번', '이름', '구분', '종류', '날수', '교시', '사유', '첨부 서류', '첨부 서류 글', '확인 방법', '확인 방법 글', '확인한 날', '신고서 날짜', '서류 받음', '안내 보냄', '적은 날', '묶음'];
/** 이 시트를 읽는 데 꼭 있어야 하는 머리글 */
const MUST = ['기록번호', '날짜', '학번', '구분', '종류'];

export interface IAttendLog {
  list: IAttend[];
  /** 읽지 못한 줄(저장할 때 그대로 다시 씀) */
  rest: string[][];
  /** 시트는 있는데 머리글을 알아볼 수 없음: 덮어쓰지 않는다 */
  broken?: boolean;
}

const list = (s: string): string[] =>
  s
    .split(',')
    .map((x) => x.trim())
    .filter((x) => x);
const iso = (s: string): string => (/^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '');

/** '출결' 시트 → 기록. 앱이 모르는 줄은 rest로 */
export function readAttendRows(rows: string[][] | undefined): IAttendLog {
  const all = (rows || []).filter((r) => r.some((v) => String(v || '').trim()));
  if (!all.length) return { list: [], rest: [] };
  const head = all[0].map((v) => String(v || '').trim());
  if (MUST.some((h) => head.indexOf(h) < 0)) return { list: [], rest: [], broken: true };
  const out: IAttendLog = { list: [], rest: [] };
  all.slice(1).forEach((r) => {
    const v = (h: string): string => (head.indexOf(h) < 0 ? '' : String(r[head.indexOf(h)] || '').trim());
    const code = v('구분') as AttendCode;
    const what = v('종류') as AttendWhat;
    const from = iso(v('날짜'));
    if (!v('기록번호') || !from || !v('학번') || ATTEND_CODES.indexOf(code) < 0 || ATTEND_WHATS.indexOf(what) < 0) {
      out.rest.push(HEAD.map((h) => v(h)));
      return;
    }
    const ps = list(v('교시')).map(Number).filter((n) => n > 0 && n < 20);
    out.list.push({
      key: v('기록번호'),
      id: v('학번'),
      name: v('이름'),
      code,
      what,
      from,
      to: iso(v('끝 날')) || from,
      days: what === '결석' ? Number(v('날수')) || 0 : 1,
      p: what === '결과' ? 1 : v('교시') === edgeName({ what, p: 0 }) && v('교시') ? 0 : ps[0] || 1,
      periods: what === '결과' ? ps : [],
      reason: v('사유'),
      proofs: list(v('첨부 서류')),
      proofText: v('첨부 서류 글'),
      hows: list(v('확인 방법')),
      howText: v('확인 방법 글'),
      seen: iso(v('확인한 날')),
      wrote: iso(v('신고서 날짜')),
      got: v('서류 받음') === 'O',
      told: Number(v('안내 보냄')) || 0,
      at: v('적은 날'),
      ...(v('묶음') ? { group: v('묶음') } : {})
    });
  });
  return out;
}

const clean = (s: string): string => cleanCellText(s).replace(/\s*\n\s*/g, ' ').trim();
/** 기록 → '출결' 시트(최근 날짜 먼저) */
export function attendRows(log: IAttendLog): string[][] {
  const l = log.list.slice().sort((a, b) => (a.from < b.from ? 1 : a.from > b.from ? -1 : a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
  return [HEAD]
    .concat(
      l.map((a) =>
        [
          a.key,
          a.from,
          a.to,
          a.id,
          a.name,
          a.code,
          a.what,
          a.what === '결석' ? String(a.days) : '',
          a.what === '결과' ? missedPeriods(a).join(', ') : a.what === '결석' ? '' : edgeName(a) || String(a.p),
          a.reason,
          a.proofs.join(', '),
          a.proofText,
          a.hows.join(', '),
          a.howText,
          a.seen,
          a.wrote,
          a.got ? 'O' : '',
          a.told ? String(a.told) : '',
          a.at,
          a.group || ''
        ].map(clean)
      )
    )
    .concat(log.rest);
}

/** 같은 기록(기록번호)은 그 자리에서 바꾸고, 없으면 더한다 */
export const putAttend = (l: IAttend[], a: IAttend): IAttend[] => (l.some((x) => x.key === a.key) ? l.map((x) => (x.key === a.key ? a : x)) : l.concat(a));
/** 같은 서류에 든 건들(날짜 순서). 한 건이면 그것만 */
export const groupOf = (l: IAttend[], a: IAttend): IAttend[] => (a.group ? byDate(l.filter((x) => x.group === a.group)) : [a]);
/** 선생님께 알린 내용(날짜·종류·교시)이 같은지 */
const sameSpan = (a: IAttend, b: IAttend): boolean =>
  a.what === b.what && a.from === b.from && a.to === b.to && (a.what === '결석' || spanText(a) === spanText(b));
/** 고쳐 저장할 때 화면보다 파일이 최신인 표시(서류 받음·안내 보냄·적은 날)는 파일 값을 이어 쓴다. 알린 내용이 바뀌었으면 안내는 다시 안 보낸 것으로 */
const keepMarks = (old: IAttend[], a: IAttend): IAttend => {
  const o = old.filter((x) => x.key === a.key)[0];
  return o ? { ...a, got: o.got, told: sameSpan(o, a) ? o.told : 0, at: o.at } : a;
};
/** 한 서류에 든 건들을 함께 넣는다. 고치면서 뺀 건은 기록에서도 뺀다 */
export function putAttendAll(l: IAttend[], set: IAttend[]): IAttend[] {
  const g = set[0].group;
  const keep = g ? l.filter((x) => x.group !== g || set.some((s) => s.key === x.key)) : l;
  return set.map((s) => keepMarks(l, s)).reduce(putAttend, keep);
}
export const newAttendKey = (now: Date = new Date()): string => `${now.getTime().toString(36)}${Math.floor(Math.random() * 46656).toString(36).padStart(3, '0')}`;

/** 기록 거르기: 달('2026-12') 목록과 학년도 전체 */
export const attendMonths = (l: IAttend[]): string[] =>
  l
    .map((a) => a.from.slice(0, 7))
    .filter((m, i, all) => all.indexOf(m) === i)
    .sort()
    .reverse();

/** 학생별로 모아 보기(번호 순서, 학생 안에서는 날짜 순서) */
export function attendByStudent(l: IAttend[]): { id: string; name: string; list: IAttend[]; sum: string }[] {
  const out: { id: string; name: string; list: IAttend[]; sum: string }[] = [];
  byDate(l).forEach((a) => {
    const g = out.filter((x) => x.id === a.id && x.name === a.name)[0];
    if (g) g.list.push(a);
    else out.push({ id: a.id, name: a.name, list: [a], sum: '' });
  });
  out.forEach((g) => {
    const parts: string[] = [];
    ATTEND_CODES.forEach((c) =>
      FORM_WHATS.forEach((w) => {
        const m = g.list.filter((a) => a.code === c && a.what === w);
        if (m.length) parts.push(`${c} ${w} ${w === '결석' ? `${m.reduce((n, a) => n + a.days, 0)}일` : `${m.length}번`}`);
      })
    );
    g.sum = parts.join(', ');
  });
  return out.sort((x, y) => (x.id < y.id ? -1 : x.id > y.id ? 1 : 0));
}

/** 엑셀로 받을 표(기록번호 없이) */
export function attendExport(l: IAttend[]): string[][] {
  return [['날짜', '학번', '이름', '구분', '종류', '교시·날수', '사유', '서류', '증빙', '안내']].concat(
    l
      .slice()
      .sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : a.id < b.id ? -1 : 1))
      .map((a) => {
        const d = docOf(a.code);
        const p = proofState(a);
        return [whenText(a), a.id, a.name, a.code, a.what, spanText(a), a.reason, d ? DOC_NAME[d] : '', p ? p.text : '', a.told ? `${a.told}분 보냄` : '안 보냄'];
      })
  );
}
