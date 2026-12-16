/**
 * 17회차 합치기 문서 시험: g1(감독 안내 바꾸기)·g2(studentPattern 고친 뒤 다시 누르기) 문장이
 * 체크리스트·관리 안내(도움말)·README·인수인계에 같은 뜻으로 들어갔는지 본다.
 */
import * as fs from 'fs';
import * as path from 'path';
import { CHANGES_NEXT_NOTE, EXAM_REPLACE_NOTE, REMIND_LOG_NOTE, STUDENT_UPN_NOTE, YEAR_STEPS } from './yearChecklist';
import { guideDef } from './guides';
import { handoverFacts } from './handoverDoc';

const ROOT = path.join(__dirname, '../../../..');
const README = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
const HANDOVER = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' })
  .map((f) => f.value)
  .join('\n');
const CHECKLIST = JSON.stringify(YEAR_STEPS);
const examLines = guideDef('exam')!.lines.map((l) => l.text);
const SEND = examLines.find((l) => l.includes('**지우고 새로 걸기** 또는 **그대로 두고 새로 더 걸기**'))!;
const LOG = examLines.find((l) => l.startsWith('**📋 예약 확인·보낸 기록**'))!;
/** 굵게·따옴표 표기를 지우고 뜻만 비교 */
const plain = (s: string): string => s.replace(/\*\*|[‘’`]/g, '');
const INTERNAL_ID = /R\d{1,2}[CUF]-\d+|\d+회차/;

describe('감독 안내 바꾸기 문장 넷: 체크리스트·도움말·README가 같은 자리에 같은 뜻', () => {
  const texts: [string, string][] = [
    ['EXAM_REPLACE_NOTE', EXAM_REPLACE_NOTE],
    ['guides', SEND],
    ['README', README]
  ];
  const pairs: [string, string][] = [
    [
      '(예약 중·보냄)가 없으면 다시 보내 주세요. 다만 그 시각 뒤 그분·채널의 옛 예약이 확인 필요로 남아 있으면 다른 화면의 안내가 이미 갔을 수 있으니 받는 분께 받았는지 먼저 확인한 뒤 다시 보내 주세요.',
      '다른 화면의 안내'
    ],
    // 18회차: 이전 예약이 없던 곳도 건너뜀, 확인 창에도 알림(문장 뜻을 실제 동작에 맞춤)
    ['이렇게 이 화면에서 보냈는지(걸었는지) 확인하지 못한 분·채널은(이전 예약이 없던 곳도) 같은 화면에서 바로 다시 눌러도 15분 동안 건너뛰고 확인 창과 결과에 따로 알려', '건너뛰지 않음'],
    ['보냄으로 남습니다. 이때 메시지 보기에는 그때 실제로 간 새 안내가 보입니다.', '실제로 간'],
    [
      '건너뜁니다(다시 읽지 못하면 아무것도 보내거나 걸지 않고 멈춤). 지우고 새로 걸기에서 옛 예약 하나가 그사이 먼저 나갔으면 이번에 보내지 않고, 그분·채널의 나머지 옛 예약은 지웁니다(그대로 두고 새로 더 걸기면 원래대로 둠).',
      '나머지 옛 예약'
    ]
  ];
  it('네 문장이 세 곳 모두에, 앞 문장 바로 뒤에', () => {
    for (const [name, t] of texts) for (const [want] of pairs) expect([name, plain(t).includes(want)]).toEqual([name, true]);
  });
  it('‘확인하지 못한 분·채널’ 문장은 결과를 알 수 없을 때 확인 필요로 남긴다는 문장 바로 뒤', () => {
    for (const [name, t] of texts) {
      const p = plain(t);
      const a = p.indexOf('이전 예약을 확인 필요로 남기니');
      const b = p.indexOf('이렇게 이 화면에서 보냈는지(걸었는지) 확인하지 못한');
      // 18회차: 사이에 할 일(지금 보내기·아침 예약·채널)을 나눠 적은 글이 들어감
      expect([name, a >= 0 && b > a && b - a < 260]).toEqual([name, true]);
    }
  });
  // 합치기: 이미 지금 보낸 곳은 옛 예약 정리만 못 했어도 같은 화면에서 그날 건너뜀(두 번 가지 않게). 아침 예약은 막지 않음
  // 19회차: 건너뛰는 것은 다시 지금 바로 보내기(올리기)로 누를 때뿐(시험 날 예약은 걸림), 아침 예약을 다시 거는 결과는 고른 방법마다
  it('옛 예약 정리만 못 한 곳: 지금 보낸 분·채널은 그날 다시 지금 보내기로 누를 때 건너뛰고, 아침 예약은 건너뛰지 않음(세 곳 같은 자리)', () => {
    for (const [name, t] of texts) {
      const p = plain(t);
      const a = p.indexOf('이전 예약 정리(지우기·보냄 적기)만 못 한 곳은 결과에 옛 예약 정리만 못 한 곳으로 알려');
      const b = p.indexOf(
        '그 가운데 지금 보낸 분·채널은 이미 갔으니 같은 화면에서는 그날 다시 지금 바로 보내기(채널은 지금 바로 올리기)로 눌러도 건너뛰고(확인 창과 결과에 이미 보낸 곳으로 알'
      );
      const b2 = p.indexOf('시험 날 예약은 그대로 걸림. 고친 안내를 꼭 다시 보내야 하면 그 줄을 지운 뒤 화면을 다시 열어 보냄)');
      const c = p.indexOf(
        '아침 예약을 건 곳은 건너뛰지 않습니다(지우고 새로 걸기로 다시 걸면 앞서 건 새 예약을 바꿔 한 벌만 남고, 그대로 두고 새로 더 걸기면 한 벌 더 걸림).'
      );
      expect([name, a >= 0 && b > a && b - a < 120 && b2 > b && c > b2 && c - b < 200]).toEqual([name, true]);
      // 예전 문장(다음 누름이 무엇이든 그날 건너뜀, 다시 걸면 늘 한 벌)은 남지 않음
      expect([name, p.includes('같은 화면에서는 그날 다시 눌러도 건너뛰고')]).toEqual([name, false]);
      expect([name, p.includes('(다시 걸면 앞서 건 새 예약을 바꿔 한 벌만 남음)')]).toEqual([name, false]);
      // 정리만 못 한 곳을 통틀어 '건너뛰지 않음'이라 하지 않는다(지금 보낸 곳은 건너뜀)
      expect([name, p.includes('정리(지우기·보냄 적기)만 못 한 곳은 건너뛰지 않고')]).toEqual([name, false]);
    }
  });
  // 19회차: 아침 예약 결과 모름 — 볼 곳은 이번 내용인 '예약 중' 줄, 다시 걸 방법은 처음 고른 방법 그대로(세 곳 같은 자리)
  it('아침 예약 확인·다시 걸기는 고른 방법에 맞춤(세 곳 같은 자리)', () => {
    for (const [name, t] of texts) {
      const p = plain(t);
      const a = p.indexOf('이전 예약을 확인 필요로 남기니');
      const b = p.indexOf(
        '시험 날 아침 예약은 📋 예약 확인·보낸 기록에서 그분·채널의 예약 중 줄 가운데 메시지 보기가 이번 내용인 줄이 있는지(그대로 두고 새로 더 걸기였으면 이전 예약도 예약 중으로 남아 있음)'
      );
      const c = p.indexOf('(아침 예약을 다시 걸 때는 처음 고른 방법 그대로: 지우고 새로 걸기면 한 벌로 바뀌고, 그대로 두고 새로 더 걸기면 남겨 둔 예약을 지우지 않음).');
      expect([name, a >= 0 && b > a && b - a < 60 && c > b && c - b < 200]).toEqual([name, true]);
      expect([name, p.includes('두 번 걸리지 않게 지우고 새로 걸기로)')]).toEqual([name, false]);
    }
  });
  it('체크리스트(배포 항목)·인수인계에도 같은 글(EXAM_REPLACE_NOTE를 그대로 씀)', () => {
    expect(CHANGES_NEXT_NOTE).toContain(EXAM_REPLACE_NOTE);
    expect(HANDOVER).toContain(EXAM_REPLACE_NOTE);
    expect(CHECKLIST).toContain(JSON.stringify(EXAM_REPLACE_NOTE).slice(1, -1));
  });
  it('이 화면이 바꾸다 멈춘 줄은 15분 안이라도 확인 필요(기록 설명 셋)', () => {
    for (const [name, t] of [
      ['REMIND_LOG_NOTE', REMIND_LOG_NOTE],
      ['guides', LOG],
      ['README', README]
    ] as [string, string][]) {
      expect([name, /바꾸다 멈춘 줄은 15분 안이라도 바로 [‘`*]*확인 필요/.test(t)]).toEqual([name, true]);
    }
    expect(HANDOVER).toContain(REMIND_LOG_NOTE);
  });
});

describe('studentPattern이 막혔을 때: 파일을 고치고 같은 단추를 다시 누름', () => {
  const want = '같은 단추(저장 또는 자동 작업 다시 준비하기)를 다시 누르면 됩니다(누를 때 파일을 다시 읽음)';
  it('체크리스트·README·인수인계', () => {
    expect(STUDENT_UPN_NOTE.endsWith(`앱은 앱 모양만 봅니다. 막히면 앱 설정 사이트의 ‘관리자 기록/실행기 자동 작업.json’에서 studentPattern을 고치거나 지운 뒤 ${want}.`)).toBe(true);
    expect(README).toContain(`같은 뜻으로 읽는 모양만 저장됨. 막히면 앱 설정 사이트의 \`관리자 기록/실행기 자동 작업.json\`에서 studentPattern을 고치거나 지운 뒤 ${want}).`);
    expect(HANDOVER).toContain(STUDENT_UPN_NOTE);
    expect(CHECKLIST).toContain(want);
  });
});

describe('새 문장에 내부 번호 없음', () => {
  it('바뀐 글 모두', () => {
    for (const t of [EXAM_REPLACE_NOTE, STUDENT_UPN_NOTE, REMIND_LOG_NOTE, SEND, LOG, README]) expect(t.match(INTERNAL_ID)).toBeNull();
  });
});
