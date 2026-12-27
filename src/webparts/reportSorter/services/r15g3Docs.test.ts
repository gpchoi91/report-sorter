/**
 * 15회차 g3 문서 시험(R15F-7·R14U-7 남은 것·R15F-9·R15C-7/R15C-6 문서·v27).
 * 체크리스트·README·release.yml·관리 안내·인수인계·도움말이 같은 순서와 같은 말을 쓰는지 본다.
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  DEPLOY_ORDER,
  EXAM_REPLACE_NOTE,
  NO_STUDENT_FIRST_NOTE,
  REMIND_CANCEL_NOTE,
  REMIND_LOG_NOTE,
  RUNNER_NO_STUDENT_NOTE,
  RUNNER_REPREPARE_NOTE,
  STUDENT_UPN_NOTE,
  TEAM_CONSENT_NOTE,
  TEAM_CONSENT_RETRY_NOTE
} from './yearChecklist';
import { guideDef } from './guides';
import { handoverFacts } from './handoverDoc';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const readSrc = (rel: string): string => fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter', rel), 'utf8');
const README = readRoot('README.md');
const YML = readRoot('.github/workflows/release.yml');
const GUIDE = readSrc('components/AdminGuide.tsx');
const HANDOVER = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' })
  .map((f) => f.value)
  .join('\n');

describe('R15F-7·R14U-7 배포 전 Entra 상태 칸 확인(⓪-1), ⓪-2는 ③-2를 먼저 하고 돌아와서', () => {
  it('체크리스트·README·release.yml(주석·요약)·관리 안내', () => {
    // 체크리스트: ⓪-1이 ⓪-2보다 앞, 그리고 운영 배포 순서에 들어감
    expect(TEAM_CONSENT_NOTE.indexOf('⓪-1 (배포 전에 먼저')).toBe(0);
    expect(TEAM_CONSENT_NOTE.indexOf('⓪-2 (Entra 권한')).toBeGreaterThan(0);
    expect(TEAM_CONSENT_NOTE).toContain('번호는 앞이지만 ③-2를 먼저 하고 돌아와서 함');
    expect(TEAM_CONSENT_NOTE).toContain('추가 로그인·연결 문제일 수 있습니다');
    expect(TEAM_CONSENT_NOTE).toContain('첫 등록을 마친 뒤');
    expect(DEPLOY_ORDER).toContain(TEAM_CONSENT_NOTE);
    // 16회차 R16F-3: ③ 확인보다 먼저는 할 수 없어 ‘② 끝나는 대로 곧바로 ③ 다시 열고 다른 일보다 먼저 ③-2’
    expect(NO_STUDENT_FIRST_NOTE).toContain('⓪-1에서 이미 조직 전체 동의가 돼 있었으면 ② 운영 배포가 끝나는 대로 곧바로');
    expect(README).toContain('**⓪-1 배포 전에 먼저 Entra `상태` 칸 확인**');
    expect(README).toContain('**번호는 앞이지만 ③-2를 먼저 하고 돌아와서** 함');
    expect(README.indexOf('**⓪-1 배포 전에 먼저')).toBeLessThan(README.indexOf('**⓪-2 Entra 권한**'));
    expect(YML).toContain('#  ⓪-1 (배포 전에 먼저, 15회차 R15F-7)');
    expect(YML).toContain('번호는 앞이지만 ③-2를 먼저 하고 돌아와서 함');
    expect(YML).toContain("⓪-1 (배포 전에 먼저) Entra 웹 버전 앱 › API 사용 권한의 TeamMember.ReadWrite.All '상태' 칸 확인");
    expect(YML).toContain('번호는 앞이지만 ③-2를 먼저 하고 돌아와서) 웹 버전 앱');
    expect(GUIDE).toContain('운영 배포 순서 ⓪-1');
    expect(GUIDE).toContain('운영 배포 순서 ⓪-2. 번호는 앞이지만 ③-2를 먼저 하고 돌아와서 함');
    // 조건만 있고 확인 단계가 없던 옛 문장이 남지 않음
    for (const t of [NO_STUDENT_FIRST_NOTE, README, YML, GUIDE]) {
      expect(t).not.toContain('. 이미 조직 전체 동의가 돼 있으면 ③-2는');
      expect(t).not.toContain('(Entra 권한, 이 기능이 처음 들어간 버전을 올린 날 한 번, ③-2 뒤)');
    }
  });
});

describe('R15F-9 문서 작은 것', () => {
  it("'❔ 확인하지 못함'이면 다시 열고 다시 보기, 계속이면 네트워크", () => {
    for (const t of [TEAM_CONSENT_NOTE, README, YML, GUIDE]) {
      expect(t).toMatch(/❔ 확인하지 못함/);
      expect(t).toMatch(/네트워크/);
    }
  });
  it('⓪-2의 선생님 확인은 ‘선생님 한 분께 부탁해’', () => {
    for (const t of [TEAM_CONSENT_NOTE, README, YML, GUIDE]) {
      expect(t).toContain('선생님 한 분께 부탁해');
      expect(t).not.toContain('선생님 한 분 계정으로');
    }
  });
  it('도움말: ‘다른 화면이 같은 옛 예약을 바꾸는 중’ 문장은 감독 안내 보내기(지금 보내기·지우고 새로 걸기) 문단에', () => {
    const lines = guideDef('exam')!.lines.map((l) => l.text);
    const send = lines.find((l) => l.includes('**지우고 새로 걸기** 또는 **그대로 두고 새로 더 걸기**'))!;
    const log = lines.find((l) => l.includes('**📋 예약 확인·보낸 기록**에서 날을 고르면'))!;
    // 16회차 R16F-7: 그대로 두고 새로 더 걸기도 건너뛰므로 모든 방법
    expect(send).toContain('어느 방법으로 보내든(지금 바로 보내기·지우고 새로 걸기·그대로 두고 새로 더 걸기) 다른 화면이 같은 날 옛 예약을 막 바꾸는 중(15분 안)이면');
    expect(log).not.toContain('옛 예약을 막 바꾸는 중');
    expect(log).not.toContain('다른 화면이 같은 옛 예약을 바꾸는 중');
  });
  it('취소·지우기 못한 까닭 세 가지(g1 R15U-5 낱말)를 체크리스트·README·도움말이 같은 말로', () => {
    for (const t of [REMIND_CANCEL_NOTE, README, lines('exam').join('\n')]) {
      expect(t).toContain('까닭을 셋으로 나눠 알려');
      expect(t).toMatch(/[‘`*]+그사이 바뀜[’`*]+\(다른 곳에서 받는 분·날짜·시각·글을 바꿨거나 다시 보내기로 다시 걸었음\)/);
      expect(t).toMatch(/[‘`*]+다른 화면이 바꾸는 중[’`*]+\(시험 감독 안내를 다른 화면이 바꿔 거는 중\)/);
      expect(t).toMatch(/[‘`*]+확인하지 못함[’`*]+\(연결·서버 문제로 지워졌는지 알 수 없음\)/);
      expect(t).toContain('앞의 둘은 아직 갈 수 있으니');
    }
    // 같은 뜻의 옛 문장이 따로 남지 않음
    expect(REMIND_CANCEL_NOTE).not.toContain('지우지 않고 ‘그사이 바뀜’으로 알리니');
  });
  it('g1·g2 문서 문장(R15F-1·R15F-3·R15C-2·R15U-1·R15U-2·R15F-4)', () => {
    expect(EXAM_REPLACE_NOTE).toContain('같은 날 옛 예약을 막 바꾸는 중(15분 안)이면 그 분·채널에는 이번에 보내거나 걸지 않고');
    expect(README).toContain('같은 날 옛 예약을 막 바꾸는 중(15분 안)이면');
    expect(REMIND_LOG_NOTE).toContain('시험 감독 › 📋 예약 확인·보낸 기록에서 골라 지우고(다른 화면의 기록에서는 고를 수 없음)');
    for (const t of [REMIND_CANCEL_NOTE, README]) expect(t).toContain('1~2분 뒤 다시 해 주세요');
    expect(TEAM_CONSENT_RETRY_NOTE).toContain('팝업 차단에 막혀도');
    expect(TEAM_CONSENT_RETRY_NOTE).toContain('‘다시 읽기’');
    expect(README).toContain('팝업 차단에 막혀도');
    expect(YML).toContain('팝업 차단에 막혀도');
    for (const t of [NO_STUDENT_FIRST_NOTE, README, GUIDE, HANDOVER]) {
      expect(t).toContain('팀 관리에서 그 팀을 연 주소를 통째로 붙여 넣');
      expect(t).not.toContain('그 팀을 열어 주소의 id를 쓰');
    }
    expect(YML).not.toContain('팀 관리에서 연 주소의 id)');
  });
});

function lines(id: string): string[] {
  return guideDef(id)!.lines.map((l) => l.text);
}

describe('R15C-7·R15C-6 문서·실행기 v27', () => {
  it('학생 계정 모양은 실행기 모든 작업이 한 규칙, studentPattern은 더하기만', () => {
    expect(STUDENT_UPN_NOTE).toContain('그룹 넣기 막기·AU·졸업생 정리·학생 명단 맞추기의 계정 찾기');
    // 16회차 합치기: 앱의 막기·AU·별칭 표시도 같은 판정을 쓰게 되어(R16C-6) '앱 판정을 바꾸지 않는다'는 글을 뺌
    expect(STUDENT_UPN_NOTE).toContain('studentPattern은 학생 모양을 더할 뿐 빼지 않습니다');
    expect(RUNNER_NO_STUDENT_NOTE).toContain('모양을 더할 뿐 빼지 않습니다');
    expect(README).toContain('실행기의 모든 작업(그룹 넣기 막기·AU·졸업생 정리·학생 명단 맞추기의 계정 찾기)이 이 모양을 늘 학생으로 보고');
  });
  it('보호값을 못 읽어도 팀에는 넣지 않고 메일 그룹은 그대로(사용자 결정)', () => {
    for (const t of [RUNNER_NO_STUDENT_NOTE, README, YML, HANDOVER]) {
      expect(t).toMatch(/보호값을 잠시 (?:못 읽|읽지 못)/);
      expect(t).toMatch(/메일 그룹(?:에는|은) 그대로/);
    }
  });
  it(`실행기 v${GRAPH_RUNBOOK_VERSION}: 문서에 v26이 남지 않음`, () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(28);
    expect(RUNNER_REPREPARE_NOTE).toContain('v24에서 v27');
    expect(README).toContain('v24 → v27');
    expect(README).toContain('**실행기 v27**');
    expect(RUNNER_REPREPARE_NOTE).toContain('이 버전은 v28');
    expect(README).toContain('**실행기 v28**');
    for (const t of [README, YML, GUIDE, HANDOVER, RUNNER_NO_STUDENT_NOTE, RUNNER_REPREPARE_NOTE]) expect(t).not.toMatch(/v26(?!\d)/);
  });
});
