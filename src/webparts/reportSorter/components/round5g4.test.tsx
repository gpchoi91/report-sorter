/**
 * @jest-environment jsdom
 */
/**
 * 5회차 g4 고침 시험: 확인 창 기본 단추(R4U-6), 대표 비밀번호 저장 성공색(R4U-15),
 * 화면 글 정리(R4U-17 원문 오류, R4U-18 '다시 시도', R4U-19 '새로 고쳐', R4U-20 학적변동 다시 시도 링크, R4U-21 감독 줄 키보드).
 * 학교 시스템에는 요청하지 않는다.
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { pwBarClass, pwSavedBar } from './M365Parts';
import { useConfirm } from './Confirm';
import { POLL_GONE_MSG } from '../services/poll';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');

describe('대표 비밀번호 저장 성공은 성공색으로(R4U-15)', () => {
  it('ok는 흐린 글이 아니라 성공 글색, 권하는 말은 둘째 줄(sub)로', () => {
    const b = pwSavedBar('대표 비밀번호를 저장했습니다.', { converted: true });
    expect(b.level).toBe('ok');
    expect(b.text.indexOf('대표 비밀번호를 저장했습니다.')).toBe(0);
    expect(b.sub).toContain('학교 대표 비밀번호를 바꾸는 것을 권합니다');
    expect(b.sub).not.toContain('판 기록');
    expect(pwBarClass('ok')).not.toBe(pwBarClass('warn'));
    expect(pwBarClass('ok')).not.toBe(pwBarClass('err'));
    const asa = read('components/AdminStudentAccounts.tsx');
    expect(asa).toMatch(/pwNote\.level === 'err' \? MessageBarType\.error : MessageBarType\.success/);
    expect(asa).not.toMatch(/MessageBarType\.error : MessageBarType\.info\}/);
  });
});

describe("확인 창 safe: 닫는 단추가 기본(주 단추·앞자리)이고 Enter 한 번에 지워지지 않는다(R4U-6)", () => {
  let root: Root | undefined;
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
  });
  it('safe면 그대로 두기가 주 단추이고 함께 지우기보다 앞', async () => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    let ask: ((m: string, ok?: string, o?: { cancelText?: string; safe?: boolean }) => Promise<boolean>) | undefined;
    const Probe = (): React.ReactElement => {
      const [a, el] = useConfirm();
      ask = a;
      return el;
    };
    const host = document.createElement('div');
    document.body.appendChild(host);
    root = createRoot(host);
    await act(async () => {
      root!.render(<Probe />);
    });
    let answer: boolean | undefined;
    await act(async () => {
      ask!('지울까요?', '함께 지우기', { cancelText: '그대로 두기', safe: true })
        .then((v) => (answer = v))
        .catch(() => undefined);
    });
    const btns = Array.prototype.slice.call(document.querySelectorAll('button')) as HTMLButtonElement[];
    const keep = btns.find((b) => (b.textContent || '').trim() === '그대로 두기')!;
    const drop = btns.find((b) => (b.textContent || '').trim() === '함께 지우기')!;
    expect(keep.className).toMatch(/ms-Button--primary/);
    expect(drop.className).not.toMatch(/ms-Button--primary/);
    expect(keep.compareDocumentPosition(drop) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    await act(async () => {
      keep.click();
    });
    expect(answer).toBe(false);
  });
});

describe('화면 글 정리(R4U-17~21)', () => {
  it('당번 사람 명단 화면은 오류 원문을 그대로 보이지 않는다(R4U-17)', () => {
    expect(read('components/DutyPool.tsx')).not.toMatch(/\(e as Error\)\.message/);
  });

  it("읽기 실패 뒤 단추는 '다시 시도'(R4U-18)", () => {
    for (const f of ['components/DutyView.tsx', 'components/ExamView.tsx', 'components/M365CenterView.tsx', 'components/M365GroupMembers.tsx', 'components/AdminAccounts.tsx', 'components/M365Enroll.tsx'])
      expect(`${f}: ${read(f)}`).not.toMatch(/text="다시 읽기"|>다시 읽기<\/Link>/);
  });

  it("'새로 고쳐'는 '🔄 새로 고침' 단추나 '앱을 닫았다 다시 열어'로(R4U-19)", () => {
    for (const f of ['components/EnrollmentView.tsx', 'services/m365Center.ts', 'services/duty.ts', 'services/poll.ts', 'components/M365Create.tsx', 'components/M365CenterView.tsx', 'components/AdminGraphRunner.tsx'])
      expect(`${f}: ${read(f)}`).not.toMatch(/새로 고쳐|새로 고친|새로 고침해|새로 고침한/);
    expect(POLL_GONE_MSG).toContain("'🔄 새로 고침'");
  });

  it('학적변동 다시 시도는 키보드로 누를 수 있는 링크(R4U-20), 감독 줄은 이름 단추로 고른다(R4U-21)', () => {
    const ev = read('components/EnrollmentView.tsx');
    expect(ev).not.toMatch(/<a onClick=/);
    expect(ev).toMatch(/<Link onClick=\{\(\) => load\(\)\}>다시 시도<\/Link>/);
    const ex = read('components/ExamView.tsx');
    expect(ex).toMatch(/aria-pressed=\{p\.name === preview\}/);
  });
});
