import { ICtx, needRoster } from './context';
import { IStudent, currentSchoolYear, toStudentId } from '../../src/webparts/reportSorter/services/classify';
import { IEnrollMove, IStudentDetail, applyEnrollment, foundKey, guessStudentUpn, isActive, mergeClassStudents, rosterYearOf, withFoundAccounts } from '../../src/webparts/reportSorter/services/myClass';
import { readDetail } from '../../src/webparts/reportSorter/services/myClassStore';
import { EnrollmentStore } from '../../src/webparts/reportSorter/services/enrollment';
import { fileLink } from '../../src/webparts/reportSorter/services/config';
import { historyOf } from '../../src/webparts/reportSorter/services/newYearApply';
import { isoDate } from '../../src/webparts/reportSorter/services/dates';

export interface IRosterStudent extends IStudent {
  id: string;
  /** 명단엔 없어 학교 계정에서 찾은 주소 */
  acctFound?: boolean;
}

/**
 * 앱 '우리 반'과 같은 반 학생 목록: 계정 명단 + 학생 상세 + 학적변동(전입·전출) 반영,
 * 명단에 계정 주소가 없는 학생(전입생 등)은 학교 계정에서 학번·이름으로 찾아 붙인다.
 * 상세·학적변동·계정 찾기가 실패해도 계정 명단만으로 돌려준다(notes에 이유).
 */
export async function classRoster(ctx: ICtx, grade: number, cls: number): Promise<{ list: IRosterStudent[]; notes: string[] }> {
  // 학생 통합 자료를 읽지 못해 명단이 비었으면 빈 반 대신 까닭을 알린다
  needRoster(ctx);
  const notes: string[] = [];
  const ry = rosterYearOf(historyOf(ctx.data.settings), currentSchoolYear());
  let details: IStudentDetail[] | undefined;
  try {
    const d = await readDetail(ctx.graph, ctx.data.settingsLoc, ry.year, grade, cls);
    if (d.state === 'ok') details = d.students;
  } catch {
    notes.push('학생 상세 파일을 읽지 못해 계정 명단만 썼습니다.');
  }
  let list = mergeClassStudents(ctx.data.students, details, grade, cls);
  const link = fileLink(ctx.cfg, ctx.data.settings, 'enroll');
  let moves: IEnrollMove[] | undefined;
  if (link && !ry.stale) {
    try {
      const b = await new EnrollmentStore(ctx.graph, link).load(undefined, { year: ry.year });
      moves = b.rows.map((r) => ({ kind: r.kind, id: r.id, name: r.name, outDate: r.outDate, inDate: r.inDate }));
    } catch {
      notes.push('학적변동 파일을 읽지 못해 전입·전출이 빠졌을 수 있습니다.');
    }
  }
  list = applyEnrollment(list, moves, grade, cls, isoDate()).filter(isActive);
  // 명단에 계정 주소가 없는 학생: 학교 계정에서 찾기(이름이 다른 줄은 빼고)
  const pool = ctx.data.students.filter((s) => !!s.email).map((s) => ({ id: toStudentId(s), email: s.email }));
  const need = list.filter((s) => !s.email && !s.mismatch);
  const found: { [k: string]: string } = {};
  await Promise.all(
    need.map(async (s) => {
      try {
        const mail = await ctx.graph.findStudentAccount(s.id, s.name, guessStudentUpn(pool, s.id));
        if (mail) found[foundKey(s.id, s.name)] = mail;
      } catch {
        /* 못 찾으면 계정 없음으로 둔다 */
      }
    })
  );
  const out = withFoundAccounts(list, found)
    .map((s) => ({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, id: s.id, ...(s.email ? { email: s.email } : {}), ...(s.acctFound ? { acctFound: true } : {}) }))
    .sort((x, y) => x.num - y.num);
  const missing = out.filter((s) => !s.email).length;
  if (missing) notes.push(`학교 계정을 찾지 못한 학생 ${missing}명(email 없음): 관리자가 간편 관리센터 › 학적변동 계정에서 만들면 됩니다.`);
  return { list: out, notes };
}
