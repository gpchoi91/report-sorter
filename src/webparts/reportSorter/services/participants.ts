/**
 * '활동은 했지만 보고서를 내지 않은 학생'을 고르는 순수 함수들.
 * 붙여넣은 참여 명단(학번·이름)을 읽고, 보고서 파일이 있는 학생을 빼서 미제출 명단을 만든다.
 */
import { IStudent, IStudentRef, dropSerial, findStudentRefs, toStudentId } from './classify';
import { sameStudentName, studentNameKey } from './studentName';

/** 참여기록 '제출 상태' 열에 들어가는 값 */
export const STATUS_SUBMITTED = '제출';
export const STATUS_NOT_SUBMITTED = '미제출(활동 참여)';
/** 미제출로 적혔던 학생이 나중에 보고서를 냄(그 학생의 '제출' 줄이 따로 있다) */
export const STATUS_LATE = '나중에 제출함(예전 미제출 기록)';
/** 잘못 표시해 취소한 미제출 */
export const STATUS_CANCELED = '미제출 표시 취소';

/**
 * 참여기록 한 줄의 종류.
 * - 빈 칸(예전 기록)·'제출' → 제출 / '나중에 제출함…'·'미제출 표시 취소' → 무시
 * - 그 밖에 '미제출'이 들어 있으면 미제출, 모르는 말은 파일이 있으면 제출(엑셀에서 손으로 '제출 완료'처럼 고친 경우)
 */
export function logKind(status: string | undefined, fileName?: string): 'submitted' | 'missing' | 'ignore' {
  const t = (status || '').trim();
  if (!t || t === STATUS_SUBMITTED) return 'submitted';
  if (t === STATUS_LATE || t === STATUS_CANCELED || t.indexOf('나중에 제출') === 0 || /표시 취소/.test(t)) return 'ignore';
  if (/미제출/.test(t)) return 'missing';
  return (fileName || '').trim() ? 'submitted' : 'ignore';
}

/** 참여기록 한 줄의 '제출 상태'가 미제출인가 */
export function isNotSubmitted(status: string | undefined): boolean {
  return logKind(status) === 'missing';
}

export interface IParseResult {
  /** 찾은 학생(중복 없이, 붙여넣은 순서대로) */
  found: (IStudent | IStudentRef)[];
  /** 학생을 찾지 못한 글자 */
  unknown: string[];
  /** 같은 이름이 여러 명이라 고르지 못한 이름과 후보 */
  ambiguous: { name: string; candidates: IStudent[] }[];
  /** 학번과 이름이 맞지 않아 이름으로 고른 줄 */
  corrected: string[];
}

function norm(text: string): string {
  return text
    .normalize('NFC')
    .replace(/[０-９]/g, (d) => String.fromCharCode(d.charCodeAt(0) - 0xfee0))
    .replace(/[\t 　]+/g, ' ');
}

/**
 * 붙여넣은 참여 명단을 읽는다.
 * - 줄, 쉼표, 세미콜론, 가운뎃점으로 나눈다. 엑셀에서 복사한 줄(학번<탭>이름)은 한 줄을 한 학생으로 본다.
 * - 학번(10415)·학년-반-번호(1-4-15)·'1학년 4반 15번'이 있으면 그것으로, 없으면 이름(명단과 똑같은 이름)으로 찾는다.
 * - 맨 앞 연번 칸은 뺀다. 학번 자리 학생과 이름이 다르면 이름을 믿고, 그 이름이 여럿이면 고르지 않고 후보로 묻는다(R5F-2)
 * - 같은 이름이 여러 명이면, 이미 찾은 학생들이 모두 한 학년이면 그 학년에서 다시 찾는다.
 * - 학생 시트 비고의 정식 이름(외국 이름)으로 적어도 찾는다. 영문 정식 이름은 띄어 쓴 낱말 여럿('MAPLE TESTNAME')이 이어져도 한 이름으로 본다.
 *   이름이 한 학생의 학생 시트 이름이면서 다른 학생의 정식 이름이면 고르지 않고 후보로 묻는다(9회차 R9F-6)
 */
export function parseParticipants(text: string, roster: IStudent[]): IParseResult {
  const found: (IStudent | IStudentRef)[] = [];
  const seen = new Set<string>();
  const unknown: string[] = [];
  const corrected: string[] = [];
  const pendingNames: string[] = [];
  const add = (s: IStudent | IStudentRef): void => {
    const id = toStudentId(s);
    if (seen.has(id)) return;
    seen.add(id);
    found.push(s);
  };
  const byId = new Map<string, IStudent>();
  roster.forEach((s) => byId.set(toStudentId(s), s));
  // 정식 이름(띄어쓰기 빼고 비교하는 열쇠): 낱말 여럿을 한 이름으로 묶을 때 쓴다
  const formalKeys = roster.map((s) => studentNameKey(s.formalName)).filter((k) => !!k);

  const ambiguous: IParseResult['ambiguous'] = [];

  const pieces = norm(dropSerial(text))
    .split(/\r?\n|[,;·/、]/)
    // 머리글 없이 '연번 학년 반 번호 이름'만 붙인 줄도 연번을 뺀다
    .map((p) => p.trim().replace(/^\d{1,3}\.? (?=[1-3] \d{1,2} \d{1,2} [^\d\s])/, ''))
    .filter(Boolean);
  for (const piece of pieces) {
    const refs = findStudentRefs(piece);
    // 숫자 넷뿐인 줄('1 1 4 15')은 '연번 학년 반 번호'인지 '학년 반 번호 …'인지 몰라, 둘 다 명단에 있으면 넣지 않고 확인하게 한다
    const four = /^([1-3]) (([1-3]) (\d{1,2})) (\d{1,2})$/.exec(piece);
    if (four && refs.length === 1 && byId.has(toStudentId(refs[0])) && byId.has(toStudentId({ grade: +four[3], cls: +four[4], num: +four[5] }))) {
      unknown.push(piece);
      continue;
    }
    if (refs.length) {
      // 한 줄에 학생 하나 + 이름이 함께 있는데 이름이 다르면(엑셀 '순번 반 번호 이름'을 학번으로 잘못 읽은 경우) 이름을 믿는다
      const words = piece.split(' ').filter((w) => /^[가-힣]{2,5}$/.test(w));
      if (refs.length === 1 && words.length === 1) {
        const st = byId.get(toStudentId(refs[0]));
        if (!st || !sameStudentName(st, words[0])) {
          const same = roster.filter((s) => s.name === words[0]);
          const mates = same.filter((s) => s.cls === refs[0].cls);
          const exact = mates.filter((s) => s.num === refs[0].num);
          const byName = exact.length === 1 ? exact : mates.length === 1 ? mates : same;
          if (byName.length === 1) {
            add(byName[0]);
            corrected.push(piece);
            continue;
          }
          if (byName.length > 1) {
            // 같은 이름이 여럿: 학번 자리 학생을 넣지 않고 누구인지 고르게 한다
            if (!ambiguous.some((a) => a.name === words[0])) ambiguous.push({ name: words[0], candidates: byName });
            continue;
          }
        }
      }
      // 명단에 있는 학번만 받는다(오타·전출생이 엉뚱한 미제출로 남지 않게). 명단을 못 읽었으면 그대로
      refs.forEach((r) => {
        const st = byId.get(toStudentId(r));
        if (st) add(st);
        else if (!roster.length) add(r);
        else unknown.push(toStudentId(r));
      });
      continue;
    }
    // 학번이 없으면 띄어쓰기로 나눈 낱말마다 이름으로 찾는다('홍길동 김철수').
    // 먼저 낱말 여럿을 이은 것이 정식 이름과 같으면 그 낱말들을 한 이름으로 묶는다('MAPLE TESTNAME 홍길동')
    const ws = piece.split(' ');
    const words2: string[] = [];
    for (let i = 0; i < ws.length; i++) {
      let took = 0;
      for (let n = Math.min(4, ws.length - i); n >= 2 && !took; n--) {
        const k = studentNameKey(ws.slice(i, i + n).join(''));
        if (formalKeys.indexOf(k) >= 0) {
          words2.push(ws.slice(i, i + n).join(' '));
          took = n;
        }
      }
      if (took) i += took - 1;
      else words2.push(ws[i]);
    }
    words2.forEach((w) => {
      let word = w.replace(/\(.*$/, '').replace(/^[^가-힣a-zA-Z0-9]+|[^가-힣a-zA-Z0-9]+$/g, '');
      if (/\s/.test(word)) {
        pendingNames.push(word);
        return;
      }
      // '홍길동님', '홍길동 학생'의 붙은 말은, 명단에 그 이름 그대로가 없을 때만 뗀다
      const bare = word.replace(/(님|학생|군|양)$/, '');
      if (bare !== word && bare.length >= 2 && !roster.some((s) => s.name === word)) word = bare;
      if (!word) return;
      if (/^(학번|이름|성명|번호|반|연번|순번|순|학년|학생|님)$/.test(word)) return; // 엑셀 머리글
      if (/^\d{1,2}$/.test(word)) return; // 순번·번호만 있는 칸
      pendingNames.push(word);
    });
  }

  // 이름은 학번으로 찾은 학생 다음에 본다(학년 좁히기에 쓰려고)
  const multi: { name: string; candidates: IStudent[] }[] = [];
  pendingNames.forEach((name) => {
    const hits = roster.filter((s) => s.name === name);
    // 학생 시트 이름이 아니라 비고의 정식 이름으로만 맞는 학생
    const formalHits = roster.filter((s) => hits.indexOf(s) < 0 && sameStudentName({ name: '', formalName: s.formalName }, name));
    if (hits.length && formalHits.length) {
      // 한 학생의 이름이면서 다른 학생의 정식 이름: 학년으로 좁히지 않고 묻는다(엉뚱한 학생을 고르지 않게)
      if (!ambiguous.some((a) => a.name === name)) ambiguous.push({ name, candidates: hits.concat(formalHits) });
      return;
    }
    const all = hits.length ? hits : formalHits;
    if (all.length === 1) add(all[0]);
    else if (all.length > 1) multi.push({ name, candidates: all });
    else unknown.push(name);
  });
  multi.forEach((m) => {
    const grades = new Set(found.map((s) => s.grade));
    const narrowed = grades.size === 1 ? m.candidates.filter((c) => grades.has(c.grade)) : m.candidates;
    if (narrowed.length === 1) add(narrowed[0]);
    else if (!ambiguous.some((a) => a.name === m.name)) ambiguous.push({ name: m.name, candidates: narrowed.length ? narrowed : m.candidates });
  });
  return { found, unknown: Array.from(new Set(unknown)), ambiguous, corrected };
}

/** 참여 학생 중 보고서 파일이 없는 학생의 학번 */
export function notSubmittedIds(participants: (IStudent | IStudentRef)[], submitted: Set<string>): string[] {
  return participants.map(toStudentId).filter((id) => !submitted.has(id));
}

/** 미제출로 고른 학번에서 이번에 파일이 있는 학생을 뺀다(파일이 있으면 제출로 본다) */
export function effectiveMissing(missing: string[], submitted: Set<string>): string[] {
  return Array.from(new Set(missing)).filter((id) => !submitted.has(id));
}

/** 학번 '10415' → { grade: 1, cls: 4, num: 15 } */
export function refFromId(id: string): IStudentRef | undefined {
  const m = /^([1-3])(\d{2})(\d{2})$/.exec(id);
  if (!m) return undefined;
  const r = { grade: +m[1], cls: +m[2], num: +m[3] };
  return r.cls >= 1 && r.num >= 1 ? r : undefined;
}
