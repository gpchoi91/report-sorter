/**
 * 시험 감독 배정표(엑셀) 읽기.
 *  - 모의고사(학력평가): 학년(병합) / 반 줄, 영역·교시 줄마다 반별 감독 번호, 오른쪽에 교시 시각(1~2 시작·끝, 3 시작·끝).
 *    반 아래 이름 줄(담임)은 감독이 아니다. 아래쪽에 운영진·방송실 대기 등 이름표 + 이름.
 *  - 중간·기말고사: 교시·과목·학년·정/부 줄마다 반별 감독 번호. 아래쪽에 고사본부, n교시 대기교사, 복도감독(층 × 교시) 표.
 * 번호는 같은 파일의 '넘버' 시트(번호 → 이름, 파일마다 다름)로 바꾼다.
 * ExcelJS는 병합 칸의 값을 병합된 모든 칸에 똑같이 돌려주므로, 병합된 학년·교시·과목·이름표는 칸마다 채워져 있다고 본다.
 */

export type ExamKind = 'mock' | 'school';

export interface IExamDuty {
  /** 교시(없으면 0 = 하루 내내) */
  period: number;
  text: string;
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
}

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
  const add = (name: string, period: number, text: string): void => {
    let p = people.find((x) => x.name === name);
    if (!p) people.push((p = { name, duties: [] }));
    if (p.duties.some((d) => d.text === text)) return;
    // 같은 교시에 두 곳(대기는 빼고)이면 겹침 경고(넘버 시트 번호·동명이인 확인용)
    const clash = period > 0 && !/대기/.test(text) && p.duties.some((d) => d.period === period && !/대기/.test(d.text));
    if (clash) {
      const w = `${name} 선생님 ${period}교시 감독이 두 곳 이상에 겹칩니다. 번호가 맞는지 확인해 주세요.`;
      if (warnings.indexOf(w) < 0) warnings.push(w);
    }
    p.duties.push({ period, text });
  };
  /** 칸 값 → 이름(번호면 넘버 시트로) */
  const who = (v: string): string | undefined => {
    if (/^\d+$/.test(v)) {
      const n = Number(v);
      if (nm[n]) return nm[n];
      if (unknownNumbers.indexOf(n) < 0) unknownNumbers.push(n);
      return undefined;
    }
    return isName(v) ? v : undefined;
  };

  let gridEnd = 0;
  if (kind === 'mock') {
    const classRow = assign.findIndex((r) => r.filter((v) => /^\d+반$/.test(flat(v))).length >= 3);
    if (classRow < 0) warnings.push('반(1반, 2반 …) 줄을 찾지 못했습니다.');
    else {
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
        places.push({ c, grade: gm ? Number(gm[1]) : 0, place: `${gm ? `${gm[1]}학년 ` : ''}${clean(row[c])}` });
      }
      let subject = '';
      for (let r = classRow + 1; r < assign.length; r++) {
        const pm = /^(\d+)교시$/.exec(flat(cell(r, 1)));
        if (flat(cell(r, 0)) && !/^\d+$/.test(flat(cell(r, 0)))) subject = cell(r, 0);
        if (!pm) continue;
        gridEnd = r;
        const period = Number(pm[1]);
        for (const pl of places) {
          const v = cell(r, pl.c);
          if (!/^\d+$/.test(v)) continue;
          const name = who(v);
          if (!name) continue;
          const t = times.find((x) => x.grades.indexOf(pl.grade) >= 0) || times[0];
          const s = t && t.start >= 0 ? hhmm(cell(r, t.start)) : '';
          const e = t && t.end >= 0 ? hhmm(cell(r, t.end)) : '';
          add(name, period, `${period}교시 ${subject ? `${subject} ` : ''}${pl.place} 감독${s ? ` (${s}${e ? `~${e}` : ''})` : ''}`);
        }
      }
      // 교시 줄 바로 아래 이름 줄(담임)은 건너뛴다
      while (gridEnd + 1 < assign.length && assign[gridEnd + 1].some((v) => isName(clean(v))) && !assign[gridEnd + 1].some((v) => LABEL_WORDS.test(flat(v)) && !isName(clean(v)))) gridEnd++;
    }
  } else {
    const head = assign.findIndex((r) => r.some((v) => flat(v) === '교시') && r.some((v) => flat(v) === '과목'));
    if (head < 0) warnings.push("'교시'·'과목' 머리글을 찾지 못했습니다.");
    else {
      const h = assign[head].map(flat);
      const cP = h.indexOf('교시');
      const cS = h.indexOf('과목');
      const cG = h.indexOf('학년');
      const classes = h.map((v, c) => ({ c, v })).filter((x) => /^\d+반$/.test(x.v));
      for (let r = head + 1; r < assign.length; r++) {
        const row = assign[r].map(flat);
        const cR = row.findIndex((v) => v === '정' || v === '부');
        if (cR < 0) continue;
        gridEnd = r;
        const period = Number(row[cP]) || Number((/(\d+)/.exec(row[cP]) || [])[1]) || 0;
        const subject = cell(r, cS);
        const grade = cG >= 0 ? cell(r, cG) : '';
        const role = row[cR] === '정' ? '정감독' : '부감독';
        for (const k of classes) {
          const v = cell(r, k.c);
          if (!/^\d+$/.test(v)) continue;
          const name = who(v);
          if (name) add(name, period, `${period}교시 ${subject} ${grade} ${k.v} ${role}`.replace(/\s+/g, ' '));
        }
      }
    }
  }

  // ---------------- 아래쪽: 복도감독 표
  const below = gridEnd + 1;
  const skip: { r0: number; c0: number } | undefined = (() => {
    for (let r = below; r < assign.length; r++) {
      const c = assign[r].findIndex((v) => flat(v) === '복도감독');
      if (c >= 0) return { r0: r, c0: c };
    }
    return undefined;
  })();
  if (skip) {
    let floorRow = -1;
    const floors: { c: number; floor: string }[] = [];
    for (let r = skip.r0 + 1; r < assign.length && floorRow < 0; r++) {
      assign[r].forEach((v, c) => c >= skip.c0 && /^\d+층$/.test(flat(v)) && floors.push({ c, floor: flat(v) }));
      if (floors.length) floorRow = r;
    }
    if (floorRow >= 0)
      for (let r = floorRow + 1; r < assign.length; r++) {
        let period = 0;
        for (let c = skip.c0; c < floors[0].c; c++) {
          const m = /^(\d+)교시$/.exec(flat(cell(r, c)));
          if (m) period = Number(m[1]);
        }
        if (!period) continue;
        for (const f of floors) {
          const name = who(cell(r, f.c));
          if (name) add(name, period, `${period}교시 복도감독 ${f.floor}`);
        }
      }
  }

  // ---------------- 아래쪽: 이름표 + 이름(운영진·방송실·고사본부·n교시 대기교사 …)
  for (let r = below; r < assign.length; r++) {
    let label = '';
    let lastRaw = '';
    for (let c = 0; c < assign[r].length; c++) {
      if (skip && r >= skip.r0 && c >= skip.c0) break;
      const v = cell(r, c);
      if (!v) continue;
      if (v === lastRaw) continue; // 병합 칸 되풀이
      lastRaw = v;
      const name = /^\d+$/.test(v) ? who(v) : isName(v) ? v : undefined;
      if (name) {
        if (label) {
          const pm = /^(\d+)교시\s*(.*)$/.exec(label);
          if (pm) add(name, Number(pm[1]), `${pm[1]}교시 ${pm[2] || '대기'}`);
          else add(name, 0, /방송/.test(label) && !/대기/.test(label) ? `${label} 대기` : label);
        }
        continue;
      }
      if (/[가-힣]/.test(v)) label = v;
    }
  }

  people.forEach((p) => p.duties.sort((a, b) => (a.period || 99) - (b.period || 99)));
  // 하루 내내(운영진·고사본부·방송실)는 맨 앞
  people.forEach((p) => p.duties.sort((a, b) => (a.period === 0 ? -1 : 0) - (b.period === 0 ? -1 : 0)));
  people.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  return { kind, examName, date: examDate(assign, o.fallbackYear, o.todayMonth), people, unknownNumbers: unknownNumbers.sort((a, b) => a - b), warnings };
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
  const lines = o.duties.map((d) => `· ${esc(d.text)}`).join('<br>');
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
