/**
 * @jest-environment jsdom
 */
/**
 * 4회차 g4 고침 시험: 대표 비밀번호 저장 막대(R3U-13·R3F-17), 실행기 확인 결과 쉬운 말(R3U-21),
 * 관리센터 기록 판정 보류(R3F-9)·일부만 읽음 안내(R3U-24), 익명 투표 안내(R3U-22), m365Center 나눈 뒤 내보내기.
 * 학교 시스템에는 요청하지 않는다.
 */
import { pwSavedBar, PW_RECYCLE_TODO } from './M365Parts';
import { peopleSourceText } from './AdminGraphRunner';
import * as center from '../services/m365Center';
import * as centerPlan from '../services/m365CenterPlan';
import { ANON_NOTE } from '../services/poll';

describe('대표 비밀번호 저장 막대(R3U-13, R3F-17)', () => {
  it('예전 파일이 휴지통에 남았으면 저장 실패(빨강)가 아니라 노랑(warn)으로 남은 일을 적는다', () => {
    const b = pwSavedBar('대표 비밀번호를 저장했습니다.', { converted: true, inRecycleBin: true });
    expect(b.level).toBe('warn');
    expect(b.text.indexOf('대표 비밀번호를 저장했습니다.')).toBe(0);
    expect(b.text).toContain(PW_RECYCLE_TODO);
    expect(b.text).toContain("'학생 대표 비밀번호.json'을 찾아 완전히 지워 주세요");
  });
  it('휴지통 없이 지웠으면 ok, 예전 모양이 아니었으면 앞 문장만', () => {
    expect(pwSavedBar('저장했습니다.', { converted: true }).level).toBe('ok');
    expect(pwSavedBar('저장했습니다.', {})).toEqual({ level: 'ok', text: '저장했습니다.' });
    expect(pwSavedBar('저장했습니다.', undefined)).toEqual({ level: 'ok', text: '저장했습니다.' });
  });
});

describe('실행기 연결 확인: 명단 출처를 쉬운 말로(R3U-21)', () => {
  it('까닭 키를 한국어로 바꾸고 실행기 원문은 자세히로 뺀다', () => {
    expect(peopleSourceText('record').text).toBe('관리자·담당자 명단: 권한 명단 사용');
    expect(peopleSourceText('config (role list missing)').text).toContain('(권한 명단 파일이 없음)');
    expect(peopleSourceText('config (no version saved by the default admin)').text).toContain('(기본 관리자가 저장한 권한 명단 버전이 없음)');
    const r = peopleSourceText('config (role list unreadable: The remote server returned an error: (404) Not Found.)');
    expect(r.text).toBe('관리자·담당자 명단: 이 화면에 저장한 명단 사용(권한 명단 파일을 읽지 못함)');
    expect(r.text).not.toMatch(/[A-Za-z]{4,}/);
    expect(r.detail).toContain('The remote server returned an error');
    expect(peopleSourceText('config').text).toContain('(권한 명단 없음)');
    expect(peopleSourceText('').text).toBe('');
  });
});

describe('관리센터 기록 판정 보류(R3F-9)와 일부만 읽음 안내(R3U-24)', () => {
  const why = '관리센터 기록 파일을 관리자·담당자가 아닌 분(가)이 마지막으로 고쳤습니다.';
  it('권한 명단을 믿을 수 있으면 예전처럼 경고하고 모든 실행을 막는다', () => {
    expect(center.historyHold(why, false)).toEqual({ tamper: why, block: why });
    expect(center.historyHold(why, false, 'rollback')).toEqual({ tamper: why, block: why });
  });
  it('명단 확인 전이면 경고 대신 보류 안내, 새 작업은 막지 않고 되돌리기만 막는다', () => {
    const a = center.historyHold(why, true);
    expect(a.tamper).toBeUndefined();
    expect(a.hold).toBe(center.HISTORY_HOLD_NOTE);
    expect(a.block).toBeUndefined();
    expect(center.historyHold(why, true, 'rollback').block).toBe(center.HISTORY_HOLD_ROLLBACK);
    expect(center.historyHold(undefined, true)).toEqual({});
  });
  it('계정·그룹 둘 다 일부만 읽었으면 둘 다 적는다', () => {
    expect(center.partialListText(true, true)).toBe('학교 계정과 그룹이 너무 많아 목록을 일부만 읽었습니다.');
    expect(center.partialListText(true, false)).toBe('학교 계정이 너무 많아 목록을 일부만 읽었습니다.');
    expect(center.partialListText(false, true)).toBe('학교 그룹이 너무 많아 목록을 일부만 읽었습니다.');
  });
  it('되돌리기는 판정할 때 rollback이라고 알린다(명단 확인 전 되돌리기만 멈춤)', async () => {
    const ops: (string | undefined)[] = [];
    const deps = {
      call: async () => {
        throw new Error('부르면 안 됨');
      },
      loadHistory: async () => ({ runs: [] }),
      saveHistory: async () => undefined,
      updateHistory: async () => ({ runs: [] }),
      me: { id: 'me', name: '담당', upn: 'mgr@x' },
      test: true,
      checkHistory: async (op?: 'rollback') => {
        ops.push(op);
        return op === 'rollback' ? center.HISTORY_HOLD_ROLLBACK : undefined;
      }
    } as unknown as center.ICDeps;
    await expect(center.rollbackCenterRun(deps, new Date().toISOString())).rejects.toThrow(center.HISTORY_HOLD_ROLLBACK);
    expect(ops).toEqual(['rollback']);
  });
});

describe('m365Center 나누기(동작 그대로)', () => {
  it("나눈 파일의 내보내기는 './m365Center'에서도 예전처럼 쓸 수 있다", () => {
    for (const k of Object.keys(centerPlan)) expect((center as Record<string, unknown>)[k]).toBe((centerPlan as Record<string, unknown>)[k]);
    expect(typeof center.buildCenterPlan).toBe('function');
    expect(typeof center.applyCenterPlan).toBe('function');
    expect(typeof center.historyTamper).toBe('function');
    expect(center.CENTER_HISTORY_FILE).toBe('간편 관리센터 기록.json');
  });
});

describe('익명 투표 안내(R3U-22)', () => {
  it("잠금 그림(🔒) 대신 ℹ️로 시작하고 관리자가 볼 수 있음을 괄호로 적는다", () => {
    expect(ANON_NOTE.indexOf('ℹ️')).toBe(0);
    expect(ANON_NOTE).not.toContain('🔒');
    expect(ANON_NOTE).toContain('(관리자는 저장 파일에서 볼 수 있음)');
  });
});
