/**
 * 13회차 g3 문서 시험(R13F-1·2·3·4·8·9·10): 체크리스트·관리 안내·인수인계·README·release.yml이 같은 뜻인지 본다.
 * 실제 학교 시스템·Graph에는 요청하지 않는다(파일 글자만 읽음).
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  CHANGES_NEXT_NOTE,
  DEPLOY_ORDER,
  EXAM_REPLACE_NOTE,
  EXTERNAL_LINK_CHECK_NOTE,
  FLOW_FIRST_NOTE,
  NEXT_AFTER_VERSION,
  NEXT_VERSION,
  NO_STUDENT_FIRST_NOTE,
  NO_STUDENT_SCOPE_NOTE,
  ROLLBACK_241_NOTE,
  TEAM_CONSENT_NOTE,
  YEAR_STEPS,
  nextVersionName
} from './yearChecklist';
import { TEAM_MEMBER_SCOPES } from './teamMembers';
import { handoverFacts } from './handoverDoc';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const readSrc = (rel: string): string => readRoot(path.join('src/webparts/reportSorter', rel));
const facts = (): { label: string; value: string }[] => handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' });

describe('R13F-8 다음 버전 이름', () => {
  it('버전 숫자를 올리기 전에는 ‘다음 버전’, 올리면 그 숫자', () => {
    expect(nextVersionName(NEXT_AFTER_VERSION)).toBe('다음 버전');
    expect(nextVersionName('2.4.17')).toBe('2.4.17');
    expect(NEXT_VERSION).toBe('2.4.2'); // 2.4.2 글은 그 이름으로 굳힘(2.4.3 운영 배포)
    // 지금 글들은 NEXT_VERSION으로 만든다
    expect(CHANGES_NEXT_NOTE.startsWith(`${NEXT_VERSION}에서 바뀐 것`)).toBe(true);
    expect(ROLLBACK_241_NOTE.startsWith(`${NEXT_VERSION}에서 2.4.1로 되돌릴 때`)).toBe(true);
    expect(facts().some((f) => f.label === `${NEXT_VERSION}에서 바뀐 것` && f.value === CHANGES_NEXT_NOTE)).toBe(true);
  });
  it('버전을 올릴 때 손으로 바꿀 곳(README·release.yml)을 운영 배포 순서 ①과 README에 적음', () => {
    expect(DEPLOY_ORDER).toContain('NEXT_AFTER_VERSION');
    expect(DEPLOY_ORDER.indexOf('NEXT_AFTER_VERSION')).toBeGreaterThan(DEPLOY_ORDER.indexOf('① 버전 숫자 맞추기'));
    expect(DEPLOY_ORDER.indexOf('NEXT_AFTER_VERSION')).toBeLessThan(DEPLOY_ORDER.indexOf('② GitHub'));
    expect(readRoot('README.md')).toContain('`NEXT_AFTER_VERSION`');
    // 38회차 R38F-5: ‘다음 버전’ 글은 2.4.2로 굳혀 두어 저절로 바뀌지 않음(README ‘바뀐 것’만 더함)
    expect(readRoot('.github/workflows/release.yml')).toContain("버전 숫자를 올리면 README에 그 버전의 '바뀐 것'을 더한다");
    expect(DEPLOY_ORDER).not.toContain('저절로 바뀝니다');
  });
});

describe('R13F-1 관리자 동의: 창이 받는 권한 모두', () => {
  const perms = TEAM_MEMBER_SCOPES.map((s) => s.replace('https://graph.microsoft.com/', ''));
  it('창이 받는 권한이 체크리스트·관리 안내·README·release 요약·인수인계 기록에 모두 있음', () => {
    expect(perms.sort()).toEqual(['Team.ReadBasic.All', 'TeamMember.ReadWrite.All']);
    const guide = readSrc('components/AdminGuide.tsx');
    const readme = readRoot('README.md');
    const yml = readRoot('.github/workflows/release.yml');
    const rec = facts().find((f) => f.label === '운영 배포 기록(확인 줄)')!.value;
    for (const p of perms) {
      expect(TEAM_CONSENT_NOTE).toContain(p);
      expect(guide).toContain(`<b>${p}</b>`);
      expect(readme).toContain(p);
      expect(rec).toContain(p);
      // 맨 위 주석과 실행 요약 두 곳
      expect(yml.split(p).length - 1).toBeGreaterThanOrEqual(2);
    }
  });
  it('동의 확인은 점검 ‘🔑 앱 권한’ 표, 시기는 학생을 넣을 수 없는 팀 첫 등록 뒤', () => {
    for (const t of [TEAM_CONSENT_NOTE, readRoot('README.md'), readSrc('components/AdminGuide.tsx')]) expect(t).toContain('🔑 앱 권한');
    expect(TEAM_CONSENT_NOTE).toContain('첫 등록을 마친 뒤');
    expect(TEAM_CONSENT_NOTE).toContain('하나만 더하면');
    const step = YEAR_STEPS.find((x) => x.id === 'noStudentTeams')!;
    expect((step.cautions || []).join(' ')).toContain('Team.ReadBasic.All');
  });
});

describe('R13F-2 학생을 넣을 수 없는 팀 첫 등록(③-2)', () => {
  it('운영 배포 순서 ③ 뒤, 체크리스트·README·release·인수인계 기록에', () => {
    expect(DEPLOY_ORDER).toContain(NO_STUDENT_FIRST_NOTE);
    // 15회차 R15F-7: ⓪-1·⓪-2가 ‘③-2를 먼저’라고 앞에서 가리키므로 ③-2 글 머리로 찾음
    expect(DEPLOY_ORDER.indexOf('③-2 (학생을 넣을 수 없는 팀 첫 등록')).toBeGreaterThan(DEPLOY_ORDER.indexOf('③ Teams를 완전히 닫았다'));
    for (const w of ['‘수업’ 형식', '배포 전에', '🚫 학생을 넣을 수 없는 팀', '대진고등학교', '코드가 늘 막']) expect(NO_STUDENT_FIRST_NOTE).toContain(w);
    expect(readRoot('README.md')).toContain('**③-2 학생을 넣을 수 없는 팀 첫 등록**');
    const yml = readRoot('.github/workflows/release.yml');
    expect(yml).toContain("③-2 (학생을 넣을 수 없는 팀 첫 등록");
    expect(yml).toContain(`#  ③-2 (${NEXT_VERSION} 운영 배포 날, ⓪-2 관리자 동의 전)`);
    expect(facts().find((f) => f.label === '운영 배포 기록(확인 줄)')!.value).toContain('학생을 넣을 수 없는 팀 첫 등록(운영 배포 순서 ③-2');
    expect(YEAR_STEPS.find((x) => x.id === 'noStudentTeams')!.when).toContain('③-2');
  });
  it('R13F-5 문서: 더한 팀은 바로, 뺀 팀은 다시 연 뒤', () => {
    expect(NO_STUDENT_SCOPE_NOTE).toContain('더한 팀은 넣기 직전에');
    expect(NO_STUDENT_SCOPE_NOTE).toContain('뺀 팀은 선생님이 앱을 닫았다 다시 연 뒤');
    expect(readRoot('README.md')).not.toContain('넣기 직전에 목록을 다시 읽으므로 앱을 다시 열지 않아도 바로 적용됩니다');
  });
});

describe('R13F-3 되돌리기 요약·안내', () => {
  it('release 요약: 되돌리기(mode=version)면 실행기 다시 준비하기를 찍지 않음', () => {
    const yml = readRoot('.github/workflows/release.yml');
    expect(yml).toContain('MODE: ${{ steps.v.outputs.mode }}');
    const i = yml.indexOf('if [ "$MODE" = main ] || [ "$MODE" = redeploy ]; then');
    const e = yml.indexOf('          else', i);
    const end = yml.indexOf('\n          fi', e);
    expect(i).toBeGreaterThan(0);
    const mainPart = yml.slice(i, e);
    // 16회차 R16C-4: 되돌린 동안 할 일은 back_lines 함수 하나(되돌리기·되돌린 운영 그대로 mode=same이 같이 씀)
    expect(yml.slice(e, end)).toContain('back_lines "되돌리기($VER)"');
    const f = yml.indexOf('          back_lines() {');
    expect(f).toBeGreaterThan(0);
    const backPart = yml.slice(f, yml.indexOf('\n          }\n', f));
    // 15회차 R15F-2: 실행기 줄(rb_line)은 실행기 버전이 바뀔 때만 다시 준비하기를 찍음
    expect(mainPart).toContain('echo "$rb_line"');
    expect(mainPart).toContain('운영 확인(바깥 링크)');
    expect(backPart).not.toContain('실행기 v2');
    expect(backPart).toContain("'자동 작업 다시 준비하기'는 누르지 않습니다");
    expect(backPart).toContain('if [ "$VER" = v2.4.1 ]');
    for (const w of ["'앱이 바꾸는 중'", "'추가 그룹'", "'그룹 넣기'", '실행기 설정도 바꾸지 않습니다']) expect(backPart).toContain(w);
  });
  it('되돌린 동안: 엑셀·간편 관리센터로 학생 넣지 않기, 앱이 바꾸는 중 줄 다시 보내지 않기, 실행기 설정 그대로', () => {
    for (const w of ['④', '‘추가 그룹’·‘반 그룹’', '‘그룹 넣기’', '학생 계정을 그룹·팀에 넣지 말고', '⑤', '까닭 ‘앱이 바꾸는 중’', '받는 분께 확인', '실행기 설정은 바꾸지 않습니다', '‘보냄 · 2번째 시도’'])
      expect(ROLLBACK_241_NOTE).toContain(w);
    const readme = readRoot('README.md');
    expect(readme).toContain('까닭 `앱이 바꾸는 중`');
    expect(readme).toContain('그동안 학생을 그룹·팀에 넣지 않음');
  });
});

describe('R13F-4 흐름 항목 업데이트 세 곳 모두 제목', () => {
  it('체크리스트·관리 안내·인수인계·README·release', () => {
    expect(FLOW_FIRST_NOTE).toContain('항목 업데이트는 세 곳 모두 제목 = 제목');
    const guide = readSrc('components/AdminGuide.tsx');
    expect(guide).toContain('<b>SharePoint › 항목 업데이트</b>(ID = ID, 제목 = 제목, 보냄 = 예)');
    expect(guide).toContain('<b>항목 업데이트</b>(ID = ID, 제목 = 제목, 실패 횟수·보냄·못 보냄 = 위 표)');
    expect(guide).toContain("where: '항목 업데이트(보냄 = 예·실패, 세 곳 모두)'");
    expect(guide).toContain('├ 항목 업데이트: 보냄 = 예(제목도)');
    expect(facts().find((f) => f.label === '예약 알림 흐름(Power Automate)')!.value).toContain('세 곳(보냄 = 예·보낸 시각·실패) 모두 제목 = 제목');
    expect(readRoot('README.md')).toContain('항목 업데이트는 세 곳 모두');
    expect(readRoot('.github/workflows/release.yml')).toContain('항목 업데이트는 세 곳 모두 제목 = 제목');
  });
});

describe('R13F-9·R13F-10 문서 맞추기', () => {
  it('③에 바깥 링크 확인(release ⑤ 목록과 같은 네 가지)', () => {
    expect(DEPLOY_ORDER).toContain(EXTERNAL_LINK_CHECK_NOTE);
    for (const w of ['‘📄 이 주 Word’', '‘파일 열기’', '‘팀즈에서 열기’', '채팅 본문 속 링크', '웹 Teams(브라우저)']) {
      expect(EXTERNAL_LINK_CHECK_NOTE).toContain(w);
    }
    expect(readRoot('README.md')).toContain('같은 때 Teams 데스크톱 앱 탭에서 바깥 링크를 확인합니다');
  });
  it('시험 감독 예약 바꾸기: 보내는 도중 몇 초는 막을 수 없다고 사실대로', () => {
    expect(EXAM_REPLACE_NOTE).not.toContain('두 번 가지 않게');
    expect(EXAM_REPLACE_NOTE).toContain('두 번 갈 수 있으니');
    expect(EXAM_REPLACE_NOTE).toContain('예약 시각 10분 전부터 10분 뒤까지는 바꾸지 말고');
    expect(readRoot('README.md')).not.toContain('먼저 보냈으면 두 번 가지 않게');
  });
});
