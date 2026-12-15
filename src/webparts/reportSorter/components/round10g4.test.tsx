/**
 * @jest-environment jsdom
 */
/**
 * 10회차 g4 시험(가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  1. 날짜 짝: 끝이 시작보다 앞이면 끝 = 시작(조용히 뒤바꾸지 않음)
 *  2. 예약 시간 범위: 하루 종일 00:00~23:50, 흐름 시각 가정 0~23시
 *  3. 시·분 두 칸 고르기(TimePick): 값 합치기·나누기, 예전 'HH:MM' 그대로 읽기, 지난 시각 못 고르기
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { fitEnd } from '../services/dates';
import { weekdaysBetween } from '../services/myClass';
import { PICK_HOURS, PICK_MINUTES, RESERVE_TIMES, canReserve, earliestReserve, fitTime, joinTime, splitTime, timeMinutes } from '../services/timePick';
import { LAST_NOTIFY_MIN, firstNotifyDay } from '../services/dutyRemind';
import { TimePick } from './TimePick';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');

let root: Root | undefined;
let host: HTMLDivElement | undefined;
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
});

describe('1. 날짜 짝: 끝이 시작보다 앞이면 끝 = 시작', () => {
  it('fitEnd: 끝이 앞이면 시작으로, 같거나 뒤면 그대로, 비면 그대로', () => {
    expect(fitEnd('2026-12-18', '2026-12-16')).toBe('2026-12-18');
    expect(fitEnd('2026-12-16', '2026-12-18')).toBe('2026-12-18');
    expect(fitEnd('2026-12-16', '2026-12-16')).toBe('2026-12-16');
    expect(fitEnd('', '2026-12-16')).toBe('2026-12-16');
    expect(fitEnd('2026-12-16', '')).toBe('');
  });
  it('알릴 날: 시작 12/18, 끝 12/16이면 12/18 하루만(예전처럼 12/16~12/18로 뒤바꾸지 않음)', () => {
    expect(weekdaysBetween('2026-12-18', '2026-12-16')).toEqual(['2026-12-18']);
    expect(weekdaysBetween('2026-12-16', '2026-12-18')).toEqual(['2026-12-16', '2026-12-17', '2026-12-18']);
  });
  it('화면: 시작을 끝보다 뒤로 바꾸면 끝도 시작으로 맞추고, 끝 칸은 시작보다 앞을 못 고르게(min)', () => {
    const notify = read('components/MyClassNotify.tsx');
    expect(notify).toContain('setTo((t) => fitEnd(f, t))');
    expect(notify).toContain('const toEff = fitEnd(from, to)');
    expect(notify).toContain('weekdaysBetween(from, toEff)');
    for (const f of ['components/AdminAcademic.tsx', 'components/DutyView.tsx']) {
      const s = read(f);
      expect(s).toContain('setTo((t) => fitEnd(f, t))');
      expect(s).toContain('onBlur={() => setTo((t) => fitEnd(from, t))}');
    }
    const tr = read('components/TrainingEditor.tsx');
    expect(tr).toContain('setEnd((x) => fitEnd(v, x))');
    expect(tr).toContain('min={start || undefined}');
  });
  it('API 학사일정(school-events): to가 from보다 앞이면 to = from', () => {
    const ops = fs.readFileSync(path.join(SRC, '../../../api/src/ops.ts'), 'utf8');
    expect(ops).toContain("fitEnd(from, date(a, 'to'))");
  });
});

describe('2. 예약 시간 범위: 하루 종일 00:00~23:50', () => {
  it('고를 수 있는 시각은 00:00부터 23:50까지 10분 단위 144개', () => {
    expect(RESERVE_TIMES).toHaveLength(144);
    expect(RESERVE_TIMES[0]).toBe('00:00');
    expect(RESERVE_TIMES[RESERVE_TIMES.length - 1]).toBe('23:50');
    expect(RESERVE_TIMES).toContain('05:30');
    expect(RESERVE_TIMES).toContain('19:40');
    expect(PICK_HOURS).toEqual(Array.from({ length: 24 }, (_, i) => (i < 10 ? `0${i}` : String(i))));
    expect(PICK_MINUTES).toEqual(['00', '10', '20', '30', '40', '50']);
  });
  it('시험 감독 화면은 예전 6~18시 목록을 쓰지 않는다', () => {
    const exam = read('components/ExamView.tsx');
    expect(exam).not.toContain('h <= 18');
    expect(exam).toContain('<TimePick label="개인 채팅 예약 시간"');
    expect(exam).toContain('<TimePick label="채널 게시 예약 시간"');
  });
  it('canReserve: 다음 날은 밤 시각도, 오늘은 10분 전까지만, 지난 날은 안 됨', () => {
    const now = new Date(2026, 11, 15, 20, 0);
    expect(canReserve('2026-12-16', '00:00', '2026-12-15', now)).toBe(true);
    expect(canReserve('2026-12-16', '23:50', '2026-12-15', now)).toBe(true);
    expect(canReserve('2026-12-15', '20:20', '2026-12-15', now)).toBe(true);
    expect(canReserve('2026-12-15', '20:10', '2026-12-15', now)).toBe(false);
    expect(canReserve('2026-12-15', '23:50', '2026-12-15', now)).toBe(true);
    expect(canReserve('2026-12-14', '23:50', '2026-12-15', now)).toBe(false);
  });
  it('earliestReserve: 지금 + 10분보다 뒤 첫 10분 단위, 23:40이 지나면 없음', () => {
    expect(earliestReserve(new Date(2026, 11, 15, 20, 0))).toBe('20:20');
    expect(earliestReserve(new Date(2026, 11, 15, 20, 9))).toBe('20:20');
    expect(earliestReserve(new Date(2026, 11, 15, 20, 10))).toBe('20:30');
    expect(earliestReserve(new Date(2026, 11, 15, 23, 39))).toBe('23:50');
    expect(earliestReserve(new Date(2026, 11, 15, 23, 40))).toBeUndefined();
    // earliestReserve가 준 시각은 canReserve로도 걸 수 있다
    const now = new Date(2026, 11, 15, 13, 47);
    expect(canReserve('2026-12-15', earliestReserve(now)!, '2026-12-15', now)).toBe(true);
  });
  it('흐름 시각 가정: 오늘 알림은 23:40 전까지(0~23시 흐름)', () => {
    expect(LAST_NOTIFY_MIN).toBe(23 * 60 + 40);
    expect(firstNotifyDay('2026-12-15', new Date(2026, 11, 15, 21, 0))).toBe('2026-12-15');
    expect(firstNotifyDay('2026-12-15', new Date(2026, 11, 15, 23, 45))).toBe('2026-12-16');
  });
  it('관리 안내: 흐름 반복 0~23시와 할 일 안내', () => {
    const g = read('components/AdminGuide.tsx');
    expect(g).not.toContain('6~18시,');
    expect(g).toContain('0~23시(하루 종일)');
    expect(g).toContain('<b>0부터 23까지 모두</b>');
    expect(g).not.toContain('18시 50분까지만');
  });
});

describe('3. 시·분 두 칸 고르기', () => {
  it('splitTime·joinTime: 예전에 저장한 HH:MM을 그대로 나누고 다시 합친다', () => {
    expect(splitTime('07:30')).toEqual({ h: '07', m: '30' });
    expect(splitTime('13:10')).toEqual({ h: '13', m: '10' });
    expect(splitTime('7:30')).toEqual({ h: '07', m: '30' });
    expect(splitTime('00:00')).toEqual({ h: '00', m: '00' });
    expect(splitTime('23:50')).toEqual({ h: '23', m: '50' });
    expect(splitTime('08:35')).toEqual({ h: '08', m: '30' });
    expect(splitTime('', '07:30')).toEqual({ h: '07', m: '30' });
    expect(splitTime('25:00', '07:30')).toEqual({ h: '07', m: '30' });
    expect(joinTime('7', '0')).toBe('07:00');
    expect(joinTime('23', '50')).toBe('23:50');
    for (const t of RESERVE_TIMES) {
      const { h, m } = splitTime(t);
      expect(joinTime(h, m)).toBe(t);
    }
    expect(timeMinutes('24:00')).toBe(-1);
  });
  it('fitTime: min보다 이르면 min으로, 아니면 그대로', () => {
    expect(fitTime('14:00', '14:20')).toBe('14:20');
    expect(fitTime('14:30', '14:20')).toBe('14:30');
    expect(fitTime('09:00')).toBe('09:00');
  });
  it('TimePick: 시·분 두 칸(aria-label 시·분), 값 합치기, 지난 시각 막기', async () => {
    let value = '07:30';
    const seen: string[] = [];
    const onChange = (v: string): void => {
      value = v;
      seen.push(v);
    };
    await mount(<TimePick label="개인 채팅 예약 시간" value={value} onChange={onChange} min="14:20" />);
    const selects = Array.from(host!.querySelectorAll('select'));
    expect(selects.map((s) => s.getAttribute('aria-label'))).toEqual(['시', '분']);
    expect(selects[0].options).toHaveLength(24);
    expect(selects[1].options).toHaveLength(6);
    expect(selects[0].value).toBe('07');
    expect(selects[1].value).toBe('30');
    expect(host!.textContent).toContain('시');
    expect(host!.textContent).toContain('분');
    expect(host!.querySelector('[role="group"]')).not.toBeNull();
    // 13시 이전은 고를 수 없고 14시는 고를 수 있다
    expect(selects[0].options[13].disabled).toBe(true);
    expect(selects[0].options[14].disabled).toBe(false);
    // 14시로 바꾸면 분 30은 그대로(14:30은 14:20 뒤라 고를 수 있음)
    await act(async () => {
      selects[0].value = '14';
      selects[0].dispatchEvent(new Event('change', { bubbles: true }));
    });
    expect(seen[seen.length - 1]).toBe('14:30');
    expect(value).toBe('14:30');
  });
  it('TimePick: 시를 바꿔 지난 시각이 되면 그 시의 첫 가능한 분으로 옮긴다', async () => {
    const seen: string[] = [];
    await mount(<TimePick value="15:00" onChange={(v) => seen.push(v)} min="14:20" />);
    const selects = Array.from(host!.querySelectorAll('select'));
    await act(async () => {
      selects[0].value = '14';
      selects[0].dispatchEvent(new Event('change', { bubbles: true }));
    });
    expect(seen).toEqual(['14:20']);
  });
  it('TimePick: 분만 바꾸면 시와 합쳐 HH:MM으로', async () => {
    const seen: string[] = [];
    await mount(<TimePick value="22:10" onChange={(v) => seen.push(v)} />);
    const selects = Array.from(host!.querySelectorAll('select'));
    await act(async () => {
      selects[1].value = '50';
      selects[1].dispatchEvent(new Event('change', { bubbles: true }));
    });
    expect(seen).toEqual(['22:50']);
  });
  it('좁은 화면에서도 한 줄(줄바꿈 없음)', () => {
    const scss = read('components/ReportSorter.module.scss');
    expect(scss).toMatch(/\.timePick \{[^}]*white-space: nowrap;[^}]*flex-wrap: nowrap;/);
  });
});
