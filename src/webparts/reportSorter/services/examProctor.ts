/**
 * 시험 감독 배정표(엑셀) 읽기.
 *  - 모의고사(학력평가): 학년(병합) / 반 줄, 영역·교시 줄마다 반별 감독 번호, 오른쪽에 교시 시각(1~2 시작·끝, 3 시작·끝).
 *    반 아래 이름 줄(담임)은 감독이 아니다. 아래쪽에 운영진·방송실 대기 등 이름표 + 이름.
 *  - 중간·기말고사: 교시·과목·학년·정/부 줄마다 반별 감독 번호. 아래쪽에 고사본부, n교시 대기교사, 복도감독(층 × 교시) 표.
 * 번호는 같은 파일의 '넘버' 시트(번호 → 이름, 파일마다 다름)로 바꾼다.
 * ExcelJS는 병합 칸의 값을 병합된 모든 칸에 똑같이 돌려주므로, 병합된 학년·교시·과목·이름표는 칸마다 채워져 있다고 본다.
 */

export type ExamKind = 'mock' | 'school';

export interface IExamPartner {
  name: string;
  /** 정감독·부감독(있을 때만) */
  role?: string;
}

export interface IExamDuty {
  /** 교시(없으면 0 = 하루 내내) */
  period: number;
  text: string;
  /** 같은 교시·같은 자리(같은 반 정/부, 같은 층, 같은 대기·본부 칸)에 함께 들어가는 선생님 */
  with?: IExamPartner[];
}

/** '함께: 김영수 선생님(부감독)' / '함께: 이경희, 조홍현 선생님'(6분 넘으면 '외 n분'), 함께가 없으면 '' */
export function partnerText(d: IExamDuty): string {
  const w = d.with || [];
  if (!w.length) return '';
  const head = w.slice(0, 6);
  const more = w.length > 6 ? ` 외 ${w.length - 6}분` : '';
  const body = head.some((x) => x.role)
    ? head.map((x) => `${x.name} 선생님${x.role ? `(${x.role})` : ''}`).join(', ')
    : `${head.map((x) => x.name).join(', ')} 선생님`;
  return `함께: ${body}${more}`;
}

/** 한 줄 글: '1교시 … 정감독 · 함께: 김영수 선생님(부감독)' */
export function dutyLine(d: IExamDuty): string {
  const w = partnerText(d);
  return w ? `${d.text} · ${w}` : d.text;
}

export interface IExamPerson {
  name: string;
  duties: IExamDuty[];
}

export interface IExamPlan {
  kind: ExamKind;
  /** '중간고사'·'기말고사'·'모의고사(학력평가)' 등 */
  examName: string;
  /** YYYY-MM-DD(못 찾으면 '') */
  date: string;
  people: IExamPerson[];
  /** 넘버 시트에 없는 번호 */
  unknownNumbers: number[];
  warnings: string[];
  /** 읽은 감독 줄 수(시험실·복도·n교시 대기·하루 내내(본부·운영진 등)) — 담당자가 빠진 표를 알아채게 */
  counts: { room: number; hall: number; wait: number; day: number };
}

type DutyKind = 'room' | 'hall' | 'wait' | 'day';

const clean = (s: string | undefined): string => (s || '').replace(/[　\s]+/g, ' ').trim();
const flat = (s: string | undefined): string => (s || '').replace(/[　\s]/g, '');

/** '넘버' 시트: 번호 칸 바로 오른쪽이 이름 */
export function numberMap(rows: string[][]): { [n: number]: string } {
  const m: { [n: number]: string } = {};
  for (const row of rows)
    for (let c = 0; c + 1 < row.length; c++) {
      const n = clean(row[c]);
      const name = clean(row[c + 1]);
      if (/^\d+$/.test(n) && name && !/^\d+$/.test(name)) m[Number(n)] = name;
    }
  return m;
}

/** 엑셀 시각(1899-12-30T08:40:00.000Z 또는 08:40) → '08:40' */
function hhmm(v: string): string {
  const m = /T(\d{2}):(\d{2})/.exec(v) || /^(\d{1,2}):(\d{2})/.exec(clean(v));
  if (!m) return '';
  return `${m[1].length === 1 ? '0' : ''}${m[1]}:${m[2]}`;
}

const LABEL_WORDS = /(본부|교시|대기|감독|운영|방송|층|학년|반$|시작|끝|영역)/;

const ymd = (y: number, m: number, d: number): string => {
  const t = new Date(y, m - 1, d);
  return t.getMonth() === m - 1 && t.getDate() === d ? `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}` : '';
};

/**
 * 시험 날짜: 위쪽 몇 줄에서 '12월 10일'·'2026-12-10'(날짜 칸)·'2026.12.10.'·'12/10'과 연도.
 * 연도가 '2026학년도'·'2026.2학기'처럼 학년도면 1·2월은 다음 해. 연도가 없으면 fallbackYear(올해)로 보되,
 * todayMonth(1~12)를 주고 지금이 9월 이후인데 시험이 1·2월이면 다음 해로 본다.
 * '2학기'만 적히고 연도가 없으면 지금이 1·2월일 때는 올해, 아니면 다음 해.
 */
export function examDate(rows: string[][], fallbackYear: number, todayMonth?: number): string {
  const top = rows.slice(0, 4).map((r) => r.map(clean).join(' ')).join(' ');
  // 연도까지 붙은 날짜(날짜 칸 '2026-12-10', '2026.12.10.', '2026년 12월 10일')
  const full = /(20[2-9]\d)\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})(?!\d)/.exec(top);
  if (full) {
    const v = ymd(Number(full[1]), Number(full[2]), Number(full[3]));
    if (v) return v;
  }
  const md = /(\d{1,2})\s*월\s*(\d{1,2})\s*일/.exec(top) || /(?:^|[^\d./-])(\d{1,2})\s*\/\s*(\d{1,2})(?![\d/])/.exec(top);
  if (!md) return '';
  const month = Number(md[1]);
  // 연도는 '학년도·학기·년·.'이 붙은 20xx만(내선 번호 '2000' 등은 연도가 아님)
  const y = /(20[2-9]\d)\s*(학년도|\.?\s*\d?\s*학기|년|\.)/.exec(top);
  let year = y ? Number(y[1]) : fallbackYear;
  const schoolYear = !!y && /학년도|학기/.test(y[2]);
  // '2학기'만 있고 연도가 없으면: 지금이 1·2월이면 그 1·2월 시험은 올해, 그 밖(9~12월 등)이면 다음 해
  const term2 = !y && /2\s*학기/.test(top) && !(todayMonth !== undefined && todayMonth <= 2);
  if (month <= 2 && (schoolYear || term2 || (!y && todayMonth !== undefined && todayMonth >= 9))) year++;
  return ymd(year, month, Number(md[2]));
}

export function parseExamSheets(assign: string[][], numbers: string[][], o: { fallbackYear: number; knownNames?: string[]; todayMonth?: number }): IExamPlan {
  const nm = numberMap(numbers);
  const known: { [n: string]: boolean } = {};
  Object.keys(nm).forEach((k) => (known[nm[Number(k)]] = true));
  (o.knownNames || []).forEach((n) => (known[n] = true));
  /** 사람 이름: 명단·넘버 시트에 있거나, 한글 2~4자(가운데 띄어 쓴 '이 영수'도), 영문 두 낱말 이상('John Kim') */
  const isName = (t: string): boolean =>
    !!t &&
    (known[t] ||
      (/^[가-힣]{2,4}$/.test(t) && !LABEL_WORDS.test(t)) ||
      (/^[가-힣]{1,2} [가-힣]{1,3}$/.test(t) && /^[가-힣]{2,4}$/.test(t.replace(/ /g, '')) && !LABEL_WORDS.test(t.replace(/ /g, ''))) ||
      /^[A-Za-z][A-Za-z.'-]*( [A-Za-z][A-Za-z.'-]*)+$/.test(t));
  const cell = (r: number, c: number): string => clean((assign[r] || [])[c]);

  const top = assign
    .slice(0, 3)
    .map((r) => r.map(flat).join(''))
    .join('');
  const kind: ExamKind = /학력평가|모의/.test(top) ? 'mock' : 'school';
  const examName = kind === 'mock' ? '모의고사(학력평가)' : /기말/.test(top) ? '기말고사' : /중간/.test(top) ? '중간고사' : '정기고사';

  const people: IExamPerson[] = [];
  const unknownNumbers: number[] = [];
  const warnings: string[] = [];
  /** 같은 자리(key)에 들어가는 사람들 → 나중에 서로 '함께' 안내 */
  const slots: { [key: string]: IExamPartner[] } = {};
  const keysOf = new Map<IExamDuty, string[]>();
  /** 줄 종류(n교시 대기는 겹침 검사에서 감독과 따로 본다) */
  const kinds = new Map<IExamDuty, DutyKind>();
  const counts = { room: 0, hall: 0, wait: 0, day: 0 };
  /** 넘버 시트 번호 → 실제로 쓰인 이름(같은 이름 두 번호 확인용) */
  const usedNums: { [name: string]: number[] } = {};
  /** 읽지 못한 감독 칸(경고 하나로 묶음) */
  const unread: string[] = [];
  const SKIP_MARK = /^([-–—x×/·.○o◯✓]|휴|없음|결)+$/i;
  const warn = (w: string): void => {
    if (warnings.indexOf(w) < 0) warnings.push(w);
  };
  const add = (name: string, period: number, text: string, key?: string, role?: string, kind: DutyKind = 'room'): void => {
    const wait = kind === 'wait';
    let p = people.find((x) => x.name === name);
    if (!p) people.push((p = { name, duties: [] }));
    if (key && !(slots[key] = slots[key] || []).some((x) => x.name === name && x.role === role)) slots[key].push(role ? { name, role } : { name });
    const same = p.duties.find((d) => d.text === text);
    if (same) {
      if (key) keysOf.set(same, (keysOf.get(same) || []).concat(key));
      return;
    }
    if (period > 0) {
      const at = p.duties.filter((d) => d.period === period);
      // 같은 교시에 감독 두 곳이면 겹침 경고(넘버 시트 번호·동명이인 확인용)
      if (!wait && at.some((d) => kinds.get(d) !== 'wait')) warn(`${name} 선생님 ${period}교시 감독이 두 곳 이상에 겹칩니다. 엑셀의 감독 번호를 확인해 주세요.`);
      // 같은 교시에 감독과 대기가 함께 적힘
      if (at.some((d) => (kinds.get(d) === 'wait') !== wait)) warn(`${name} 선생님 ${period}교시에 감독과 대기가 함께 적혀 있어 둘 다 안내합니다. 둘 중 하나가 잘못이면 엑셀을 고쳐 다시 올려 주세요.`);
    }
    const duty: IExamDuty = { period, text };
    if (key) keysOf.set(duty, [key]);
    kinds.set(duty, kind);
    counts[kind]++;
    p.duties.push(duty);
  };
  /** 칸 값 → 이름(번호면 넘버 시트로) */
  const who = (v: string): string | undefined => {
    if (/^\d+$/.test(v)) {
      const n = Number(v);
      if (nm[n]) {
        const u = (usedNums[nm[n]] = usedNums[nm[n]] || []);
        if (u.indexOf(n) < 0) u.push(n);
        return nm[n];
      }
      if (unknownNumbers.indexOf(n) < 0) unknownNumbers.push(n);
      return undefined;
    }
    return isName(v) ? v : undefined;
  };

  let gridEnd = 0;
  let head0 = -1;
  let mockGrid = false;
  if (kind === 'mock') {
    const classRow = assign.findIndex((r) => r.filter((v) => /^\d+반$/.test(flat(v))).length >= 3);
    if (classRow < 0) warnings.push('반(1반, 2반 …) 줄을 찾지 못했습니다.');
    else {
      mockGrid = true;
      const places: { c: number; grade: number; place: string }[] = [];
      const times: { grades: number[]; start: number; end: number }[] = [];
      const row = assign[classRow];
      for (let c = 0; c < row.length; c++) {
        const lab = flat(row[c]);
        if (!lab) continue;
        const tm = /^([\d~]+)(시작|끝)$/.exec(lab);
        if (tm) {
          const g = tm[1].split('~').map(Number);
          const grades: number[] = [];
          for (let x = g[0]; x <= g[g.length - 1]; x++) grades.push(x);
          let t = times.find((x) => x.grades.join() === grades.join());
          if (!t) times.push((t = { grades, start: -1, end: -1 }));
          if (tm[2] === '시작') t.start = c;
          else t.end = c;
          continue;
        }
        const gm = /(\d)학년/.exec(flat(cell(classRow - 1, c)));
        // '응시인원'·'비고' 같은 숫자 칸은 감독 장소가 아님
        if (/(인원|인원수|학생수|시간|비고|합계)$/.test(lab)) continue;
        places.push({ c, grade: gm ? Number(gm[1]) : 0, place: `${gm ? `${gm[1]}학년 ` : ''}${clean(row[c])}` });
      }
      let subject = '';
      for (let r = classRow + 1; r < assign.length; r++) {
        const pm = /^제?(\d+)교시(?![가-힣])/.exec(flat(cell(r, 1)));
        if (flat(cell(r, 0)) && !/^\d+$/.test(flat(cell(r, 0)))) subject = cell(r, 0);
        if (!pm) continue;
        gridEnd = r;
        const period = Number(pm[1]);
        for (const pl of places) {
          const v = cell(r, pl.c);
          if (!/^\d+$/.test(v)) {
            // 반·장소 칸만(영역·교시 이름 칸은 아님)
            if (v && /(\d+반|층|홈베이스|실|관)$/.test(flat(pl.place)) && !SKIP_MARK.test(flat(v))) unread.push(`${period}교시 ${pl.place} '${v}'`);
            continue;
          }
          const name = who(v);
          if (!name) continue;
          const t = times.find((x) => x.grades.indexOf(pl.grade) >= 0) || times[0];
          const s = t && t.start >= 0 ? hhmm(cell(r, t.start)) : '';
          const e = t && t.end >= 0 ? hhmm(cell(r, t.end)) : '';
          add(name, period, `${period}교시 ${subject ? `${subject} ` : ''}${pl.place} 감독${s ? ` (${s}${e ? `~${e}` : ''})` : ''}`, `m|${period}|${subject}|${pl.c}`);
        }
      }
      // 교시 줄 바로 아래 이름 줄(담임)은 건너뛴다
      while (gridEnd + 1 < assign.length && assign[gridEnd + 1].some((v) => isName(clean(v))) && !assign[gridEnd + 1].some((v) => LABEL_WORDS.test(flat(v)) && !isName(clean(v)))) gridEnd++;
    }
  } else {
    const head = assign.findIndex((r) => r.some((v) => flat(v) === '교시') && r.some((v) => flat(v) === '과목'));
    head0 = head;
    if (head < 0) warnings.push("'교시'·'과목' 머리글을 찾지 못했습니다.");
    else {
      const h = assign[head].map(flat);
      const cP = h.indexOf('교시');
      const cS = h.indexOf('과목');
      const cG = h.indexOf('학년');
      // 감독 장소 칸: 교시·과목·학년 칸 오른쪽의 '1반'…'10반'과 장소 이름('4층[홈베이스]'·'도서관'·'시청각실' …)
      const after = Math.max(cP, cS, cG);
      // 끝이 층·실·관·강당이거나 '홈베이스'·'[…]'가 든 머리글. '시험실 수'·'실시여부'·'인원' 같은 칸은 아님
      const PLACE = /(층|실|관|강당|홈베이스)(\[.*\])?$|홈베이스|^\d+층/;
      const NOT_PLACE = /(수|인원|시간|여부|시작|끝|종료|비고|합계|실시)/;
      const cols = h.map((v, c) => ({ c, v: /^\d+반$/.test(v) ? v : cell(head, c) })).filter((x) => x.c > after && flat(x.v) && !/^(정|부|정부|정\/부|구분)$/.test(flat(x.v)));
      const classes = cols.filter((x) => /^\d+반$/.test(flat(x.v)) || (PLACE.test(flat(x.v)) && !NOT_PLACE.test(flat(x.v).replace(/\[.*\]$/, ''))));
      const others = cols.filter((x) => classes.indexOf(x) < 0);
      let prev = { period: 0, subject: '', grade: '' };
      for (let r = head + 1; r < assign.length; r++) {
        const row = assign[r].map(flat);
        const cR = row.findIndex((v) => /^(정|부)(감독)?$/.test(v));
        if (cR < 0) continue;
        gridEnd = r;
        // 교시: '1'·'1교시'만(시각 '08:40~09:30'은 교시가 아님). 빈칸이면 바로 위 줄 교시.
        // 과목·학년이 빈칸이고 교시가 위 줄과 같으면(병합하지 않은 부감독 줄) 위 줄 값을 쓴다
        const pm = /^(\d+)$/.exec(row[cP] || '') || /^제?(\d+)교시/.exec(row[cP] || '');
        const period = row[cP] ? (pm ? Number(pm[1]) : 0) : prev.period;
        const same = !!period && period === prev.period;
        const g0 = cG >= 0 ? cell(r, cG) : '';
        const grade = g0 || (same ? prev.grade : '');
        // 과목은 같은 교시·같은 학년일 때만 위 줄 값(다른 학년 줄로 번지지 않게)
        const subject = cell(r, cS) || (same && grade === prev.grade ? prev.subject : '');
        prev = { period, subject, grade };
        if (!period) {
          warn(`${r + 1}번째 줄은 교시('${cell(r, cP)}')를 읽지 못해 안내하지 않습니다. 교시 칸에 1 또는 1교시처럼 적어 주세요.`);
          continue;
        }
        const role = row[cR][0] === '정' ? '정감독' : '부감독';
        for (const k of others)
          if (/^\d+$/.test(cell(r, k.c)))
            warn(`'${clean(k.v)}' 칸은 감독 장소가 아니라고 보고 건너뛰었습니다. 이 칸이 감독 장소라면 엑셀 머리글을 '3반'·'4층'·'시청각실'처럼 바꿔 주세요.`);
        for (const k of classes) {
          const v = cell(r, k.c);
          if (!v) continue;
          if (!/^\d+$/.test(v) && !known[v]) {
            if (!SKIP_MARK.test(flat(v))) unread.push(`${period}교시 ${grade ? `${grade} ` : ''}${k.v} ${role} '${v}'`);
            continue;
          }
          const name = who(v);
          if (name) add(name, period, `${period}교시 ${subject} ${grade} ${k.v} ${role}`.replace(/\s+/g, ' '), `s|${period}|${grade || subject}|${k.c}`, role);
        }
      }
    }
  }

  // ---------------- 아래쪽: 복도감독 표(층 × 교시)
  // 제목에 '복도'가 들어가고 바로 아래 줄에 'n층' 칸이 있으면 그 칸부터('복도감독'·'복도 및 대기실 감독').
  // 제목이 없어도 'n층' 칸이 둘 이상 나란하고 그 아래 왼쪽에 'n교시'가 있으면 표로 본다.
  const below = gridEnd + 1;
  const isFloor = (v: string): boolean => /^\d+층/.test(flat(v));
  const PERIOD = /^제?(\d+)교시(?![가-힣])/;
  const floorsNear = (r: number, c0: number): boolean => {
    for (let rr = r + 1; rr < Math.min(assign.length, r + 4); rr++) if (assign[rr].some((v, c) => c >= c0 && isFloor(v))) return true;
    return false;
  };
  const skip: { r0: number; c0: number; title: string } | undefined = (() => {
    for (let r = below; r < assign.length; r++)
      for (let c = 0; c < assign[r].length; c++) {
        const f = flat(assign[r][c]);
        // 표 제목 모양('복도감독'·'복도 및 대기실 감독')만. '※ 복도 순찰 유의' 같은 안내 글은 아님
        if (!/^복도.{0,15}감독$/.test(f) || !floorsNear(r, c)) continue;
        return { r0: r, c0: c, title: clean(assign[r][c]) };
      }
    for (let r = below; r < assign.length; r++) {
      const fc = assign[r].map((v, c) => (isFloor(v) ? c : -1)).filter((c) => c >= 0);
      if (fc.length < 2) continue;
      for (let rr = r + 1; rr < Math.min(assign.length, r + 3); rr++) {
        const pc = assign[rr].findIndex((v, c) => c < fc[0] && PERIOD.test(flat(v)));
        if (pc >= 0) return { r0: r, c0: pc, title: '복도감독' };
      }
    }
    return undefined;
  })();
  /** 복도 표가 차지하는 곳(이름표 읽기에서 건너뜀) */
  let hall = { r1: -1, c0: skip ? skip.c0 : 0, c1: -1 };
  if (skip) {
    let floorRow = -1;
    const floors: { c: number; floor: string }[] = [];
    for (let r = skip.r0; r < assign.length && floorRow < 0; r++) {
      // 병합된 층 머리글은 칸마다 되풀이되지만 그대로 둔다(같은 사람·같은 글은 add가 한 번만 넣음)
      assign[r].forEach((v, c) => c >= skip.c0 && isFloor(v) && floors.push({ c, floor: clean(v) }));
      if (floors.length) floorRow = r;
    }
    if (floorRow >= 0) {
      hall = { r1: floorRow, c0: skip.c0, c1: floors[floors.length - 1].c };
      // 교시 칸: 첫 교시 줄에서 층 칸에 가장 가까운(왼쪽) 'n교시' 한 칸으로 고정(제목이 층 위에만 있어도 찾음).
      // 그 칸이 비고 층 칸에 이름이 있으면 위 교시의 둘째 줄, 빈 줄 하나는 넘어가고, 그 밖에 교시 줄이 끊기면 복도 표 끝
      let pc = -1;
      let last = 0;
      const periodAt = (r: number): number => {
        const m = PERIOD.exec(flat(cell(r, pc)));
        return m ? Number(m[1]) : 0;
      };
      const filled = (r: number): boolean => floors.some((f) => !!cell(r, f.c));
      /** 교시 칸이 빈 둘째 줄: 층 칸이 번호·명단 이름뿐이고 표 왼쪽에 다른 글(예비·방송실 등)이 없을 때만 */
      const second = (r: number): boolean =>
        filled(r) &&
        floors.every((f) => !cell(r, f.c) || /^\d+$/.test(cell(r, f.c)) || known[cell(r, f.c)]) &&
        assign[r].every((v, c) => c >= floors[0].c || c < hall.c0 || !clean(v));
      for (let r = floorRow + 1; r < assign.length; r++) {
        if (pc < 0) {
          for (let c = floors[0].c - 1; c >= 0 && pc < 0; c--) if (PERIOD.test(flat(cell(r, c)))) pc = c;
          if (pc < 0) continue;
          hall.c0 = Math.min(hall.c0, pc);
        }
        let period = periodAt(r);
        if (!period && !cell(r, pc) && last && second(r)) period = last;
        if (!period) {
          // 빈 줄 하나 뒤에 다음 교시가 이어지면 같은 표(같거나 앞 교시로 돌아가면 다른 표)
          if (!cell(r, pc) && !filled(r) && r + 1 < assign.length && periodAt(r + 1) > last) continue;
          break;
        }
        last = period;
        hall.r1 = r;
        for (const f of floors) {
          const name = who(cell(r, f.c));
          if (name) add(name, period, `${period}교시 ${skip.title} ${f.floor}`, `h|${period}|${f.floor}`, undefined, 'hall');
        }
      }
    }
  }

  // ---------------- 아래쪽: 이름표 + 이름(운영진·방송실·고사본부·n교시 대기교사 …)
  for (let r = below; r < assign.length; r++) {
    let label = '';
    let lastRaw = '';
    for (let c = 0; c < assign[r].length; c++) {
      if (skip && r >= skip.r0 && r <= hall.r1 && c >= hall.c0 && c <= hall.c1) continue;
      const v = cell(r, c);
      if (!v) continue;
      if (v === lastRaw) continue; // 병합 칸 되풀이
      lastRaw = v;
      const name = /^\d+$/.test(v) ? who(v) : isName(v) ? v : undefined;
      if (name) {
        if (label) {
          const pm = /^(\d+)교시\s*(.*)$/.exec(label);
          if (pm) {
            // 'n교시'만 적힌 이름표는 어떤 표인지 몰라 '대기'로 읽는다(모르는 표 모양일 수 있어 경고)
            if (!pm[2]) {
              const w = `아래쪽 표의 '${pm[1]}교시' 옆 이름(${name} 등)을 '${pm[1]}교시 대기'로 보고 안내합니다. 대기가 아니면 그 표 위에 '복도감독'처럼 제목을 적어 주세요.`;
              if (!warnings.some((x) => x.indexOf(`'${pm[1]}교시' 옆 이름`) >= 0)) warn(w);
            }
            add(name, Number(pm[1]), `${pm[1]}교시 ${pm[2] || '대기'}`, `l|${pm[1]}|${pm[2] || '대기'}`, undefined, 'wait');
          } else add(name, 0, /방송/.test(label) && !/대기/.test(label) ? `${label} 대기` : label, `l|0|${label}`, undefined, 'day');
        }
        continue;
      }
      if (/[가-힣]/.test(v)) label = v;
    }
  }

  if (unread.length)
    warn(`번호가 아니라 읽지 못한 감독 칸이 ${unread.length}개 있습니다(${unread.slice(0, 3).join(', ')}${unread.length > 3 ? ' …' : ''}). 감독 번호로 고쳐 다시 올려 주세요.`);
  Object.keys(usedNums).forEach((name) => {
    const u = usedNums[name];
    if (u.length > 1) warn(`넘버 시트에 '${name}' 선생님이 ${u.sort((a, b) => a - b).join('번·')}번 두 번호로 적혀 있어 한 분으로 합쳐 안내합니다. 같은 이름의 다른 선생님이면 넘버 시트 이름을 구분해 주세요.`);
  });

  if (kind === 'mock' && mockGrid && !counts.room) warn('시험실 감독을 하나도 찾지 못했습니다. 교시 칸(1교시·2교시 …)과 반 칸의 번호를 확인해 주세요.');
  if (kind === 'school' && head0 >= 0 && !counts.room) warn('시험실 감독을 하나도 찾지 못했습니다. 정/부 칸에 정·부가 적혀 있는지 확인해 주세요.');
  // 한 자리에 정감독(부감독)이 두 분 이상이면 표 모양을 모르는 것이라 '함께'를 붙이지 않고 경고
  Object.keys(slots).forEach((k) => {
    const sl = slots[k];
    if (k[0] === 's' && sl.some((x) => sl.filter((y) => y.role === x.role).length > 1)) {
      const [, per] = k.split('|');
      warn(`${per}교시 한 시험실에 같은 역할(정감독 또는 부감독)이 두 분 이상 적혀 있어 '함께' 안내를 넣지 않았습니다. 엑셀을 확인해 주세요.`);
      slots[k] = [];
    }
  });

  // 함께 들어가는 선생님(자기 자신·같은 이름은 뺌)
  people.forEach((p) =>
    p.duties.forEach((d) => {
      const w: IExamPartner[] = [];
      (keysOf.get(d) || []).forEach((k) => slots[k].forEach((x) => x.name !== p.name && !w.some((y) => y.name === x.name && y.role === x.role) && w.push(x)));
      if (w.length) d.with = w;
    })
  );
  people.forEach((p) => p.duties.sort((a, b) => (a.period || 99) - (b.period || 99)));
  // 하루 내내(운영진·고사본부·방송실)는 맨 앞
  people.forEach((p) => p.duties.sort((a, b) => (a.period === 0 ? -1 : 0) - (b.period === 0 ? -1 : 0)));
  people.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  return { kind, examName, date: examDate(assign, o.fallbackYear, o.todayMonth), people, unknownNumbers: unknownNumbers.sort((a, b) => a - b), warnings, counts };
}

// ---------------------------------------------------------------- 메시지

const DOW = ['일', '월', '화', '수', '목', '금', '토'];
export function examDayLabel(iso: string): string {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso || '')) return '';
  const [y, m, d] = iso.split('-').map(Number);
  return `${m}/${d}(${DOW[new Date(y, m - 1, d).getDay()]})`;
}

const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export function examMessageHtml(o: {
  appName: string;
  name: string;
  date: string;
  examName: string;
  duties: IExamDuty[];
  channelName?: string;
  today?: boolean;
  /** 개인 채팅에도 붙일 감독배정표(눌러서 여는 링크) */
  file?: { name: string; url: string };
  /** 담당자가 덧붙이는 말 */
  extra?: string;
}): string {
  // 함께 들어가는 선생님은 다음 줄에(모바일에서도 한눈에)
  const lines = o.duties
    .map((d) => {
      const w = partnerText(d);
      return `· ${esc(d.text)}${w ? `<br>&nbsp;&nbsp;&nbsp;${esc(w)}` : ''}`;
    })
    .join('<br>');
  const where = o.channelName ? `Teams <b>${esc(o.channelName)}</b> 채널` : 'Teams 채널';
  return (
    `<p><b>[${esc(o.appName)}에서 보내는 알림]</b></p>` +
    `<p>${esc(o.name)} 선생님, ${o.today === false ? '' : '오늘 '}${examDayLabel(o.date)} ${esc(o.examName)} 감독 안내입니다.</p>` +
    `<p>${lines}</p>` +
    extraHtml(o.extra) +
    `<p>자세한 사항은 ${where}에 올라간 감독배정표 첨부파일을 꼭 확인해 주세요.</p>` +
    (o.file ? `<p>📎 첨부: <a href="${esc(o.file.url)}">${esc(o.file.name)}</a></p>` : '')
  );
}

/** 덧붙이는 말(줄바꿈 유지) */
function extraHtml(t?: string): string {
  const v = (t || '').trim();
  return v ? `<p>${esc(v).replace(/\n/g, '<br>')}</p>` : '';
}

export function examChannelHtml(o: {
  appName: string;
  date: string;
  examName: string;
  fileName: string;
  fileUrl: string;
  count: number;
  /** 예약 게시(흐름)는 배너를 못 쓰므로 제목·그림을 글 안에 넣는다 */
  title?: string;
  imagesHtml?: string;
  extra?: string;
  /** 실제로 올린(예약한) 선생님 */
  by?: string;
}): string {
  return (
    (o.title ? `<h2>${esc(o.title)}</h2>` : '') +
    (o.imagesHtml || '') +
    `<p><b>${examDayLabel(o.date)} ${esc(o.examName)} 감독배정표</b></p>` +
    `<p>자세한 배정은 첨부파일을 확인해 주세요.</p>` +
    extraHtml(o.extra) +
    `<p>📎 <a href="${esc(o.fileUrl)}">${esc(o.fileName)}</a></p>` +
    `<p style="color:#6b7280">${esc(o.appName)}에서 ${o.by ? `${esc(o.by)} 선생님이 ` : ''}올림</p>`
  );
}

/** 예약 목록 제목: '감독|날짜|이메일' / 채널 게시: '감독채널|날짜' */
export const examTitle = (date: string, email: string): string => `감독|${date}|${email.toLowerCase()}`;
export const examChannelTitle = (date: string): string => `감독채널|${date}`;
/** 흐름이 채널로 보내는 줄의 받는 사람: 'channel|팀 id|채널 id' */
export const channelTarget = (teamId: string, channelId: string): string => `channel|${teamId}|${channelId}`;
export const isExamTitle = (t: string | undefined): boolean => /^감독(채널)?\|/.test(t || '');
