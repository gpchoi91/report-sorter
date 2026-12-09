/**
 * '활동은 했지만 보고서를 내지 않은 학생'을 고르는 순수 함수들.
 * 붙여넣은 참여 명단(학번·이름)을 읽고, 보고서 파일이 있는 학생을 빼서 미제출 명단을 만든다.
 */
import { IStudent, IStudentRef, findStudentRefs, toStudentId } from './classify';

/** 참여기록 '제출 상태' 열에 들어가는 값 */
export const STATUS_SUBMITTED = '제출';
export const STATUS_NOT_SUBMITTED = '미제출(활동 참여)';

/** 참여기록 한 줄의 '제출 상태'가 미제출인가(예전 기록처럼 비어 있으면 제출) */
export function isNotSubmitted(status: string | undefined): boolean {
  return /미제출/.test(status || '');
}

export interface IParseResult {
  /** 찾은 학생(중복 없이, 붙여넣은 순서대로) */
  found: (IStudent | IStudentRef)[];
  /** 학생을 찾지 못한 글자 */
  unknown: string[];
  /** 같은 이름이 여러 명이라 고르지 못한 이름과 후보 */
  ambiguous: { name: string; candidates: IStudent[] }[];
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
 * - 같은 이름이 여러 명이면, 이미 찾은 학생들이 모두 한 학년이면 그 학년에서 다시 찾는다.
 */
export function parseParticipants(text: string, roster: IStudent[]): IParseResult {
  const found: (IStudent | IStudentRef)[] = [];
  const seen = new Set<string>();
  const unknown: string[] = [];
  const pendingNames: string[] = [];
  const add = (s: IStudent | IStudentRef): void => {
    const id = toStudentId(s);
    if (seen.has(id)) return;
    seen.add(id);
    found.push(s);
  };
  const byId = new Map<string, IStudent>();
  roster.forEach((s) => byId.set(toStudentId(s), s));

  const pieces = norm(text || '')
    .split(/\r?\n|[,;·]/)
    .map((p) => p.trim())
    .filter(Boolean);
  for (const piece of pieces) {
    const refs = findStudentRefs(piece);
    if (refs.length) {
      // 한 줄에 학생 하나 + 이름이 함께 있는데 이름이 다르면(엑셀 '순번 반 번호 이름'을 학번으로 잘못 읽은 경우) 이름을 믿는다
      const words = piece.split(' ').filter((w) => /^[가-힣]{2,5}$/.test(w));
      if (refs.length === 1 && words.length === 1) {
        const st = byId.get(toStudentId(refs[0]));
        if (!st || st.name !== words[0]) {
          const hits = roster.filter((s) => s.name === words[0] && s.cls === refs[0].cls);
          const byName = hits.length === 1 ? hits : roster.filter((s) => s.name === words[0]);
          if (byName.length === 1) {
            add(byName[0]);
            continue;
          }
        }
      }
      refs.forEach((r) => add(byId.get(toStudentId(r)) || r));
      continue;
    }
    // 학번이 없으면 띄어쓰기로 나눈 낱말마다 이름으로 찾는다('홍길동 김철수')
    piece.split(' ').forEach((w) => {
      const word = w.replace(/^[^가-힣a-zA-Z0-9]+|[^가-힣a-zA-Z0-9]+$/g, '');
      if (!word) return;
      if (/^(학번|이름|성명|번호|반|순번|학년)$/.test(word)) return; // 엑셀 머리글
      if (/^\d{1,2}$/.test(word)) return; // 순번·번호만 있는 칸
      pendingNames.push(word);
    });
  }

  // 이름은 학번으로 찾은 학생 다음에 본다(학년 좁히기에 쓰려고)
  const ambiguous: { name: string; candidates: IStudent[] }[] = [];
  const multi: { name: string; candidates: IStudent[] }[] = [];
  pendingNames.forEach((name) => {
    const hits = roster.filter((s) => s.name === name);
    if (hits.length === 1) add(hits[0]);
    else if (hits.length > 1) multi.push({ name, candidates: hits });
    else unknown.push(name);
  });
  multi.forEach((m) => {
    const grades = new Set(found.map((s) => s.grade));
    const narrowed = grades.size === 1 ? m.candidates.filter((c) => grades.has(c.grade)) : m.candidates;
    if (narrowed.length === 1) add(narrowed[0]);
    else if (!ambiguous.some((a) => a.name === m.name)) ambiguous.push({ name: m.name, candidates: narrowed.length ? narrowed : m.candidates });
  });
  return { found, unknown: Array.from(new Set(unknown)), ambiguous };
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
