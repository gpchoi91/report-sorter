import { REQUEST_AUTO_OFF, needsRequestAutoOff } from './config';
import { FEATURE_TABS, GUIDES, buildTexts, diffGuide, diffTabs, featureIntro, featureTabs, firstTab, guideDraft, resolveGuide, richParts, visibleLines } from './guides';

describe('guides', () => {
  it('안내 id가 겹치지 않는다', () => {
    const ids = GUIDES.map((g) => g.id);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('굵게 표시를 나눈다', () => {
    expect(richParts('**받은 회람**에서 **확인**')).toEqual([{ t: '받은 회람', b: true }, { t: '에서 ' }, { t: '확인', b: true }]);
    expect(richParts('그냥 글')).toEqual([{ t: '그냥 글' }]);
  });

  it('보일 사람과 기능 조건으로 줄을 거른다', () => {
    const lines = [{ text: 'a' }, { text: 'b', who: 'managers' as const }, { text: 'c', who: 'admin' as const }, { text: 'd', feature: 'duty' }, { text: '  ' }];
    const t = (ctx: { admin: boolean; manager: boolean }): string[] => visibleLines(lines, { ...ctx, visible: (k) => k !== 'duty' }).map((l) => l.text);
    expect(t({ admin: false, manager: false })).toEqual(['a']);
    expect(t({ admin: false, manager: true })).toEqual(['a', 'b']);
    expect(t({ admin: true, manager: false })).toEqual(['a', 'b', 'c']);
  });

  it('고치지 않으면 저장할 것이 없다', () => {
    const drafts: { [id: string]: ReturnType<typeof guideDraft> } = {};
    GUIDES.forEach((g) => (drafts[g.id] = guideDraft(g.id)));
    expect(buildTexts({ chat: { who: '모든 선생님', desc: '설명' } }, { chat: { who: '모든 선생님', desc: '설명' } }, drafts)).toBeUndefined();
  });

  it('고친 칸만 저장하고 다시 읽으면 고친 글이 보인다', () => {
    const d = guideDraft('circular');
    const edited = { ...d, title: '새 제목', lines: [...d.lines.slice(1), { text: '  새 줄  ', who: 'admin' as const }] };
    const x = diffGuide('circular', edited)!;
    expect(x.title).toBe('새 제목');
    expect(x.intro).toBeUndefined();
    expect(x.lines![x.lines!.length - 1]).toEqual({ text: '새 줄', who: 'admin' });
    const texts = buildTexts({ chat: { who: '', desc: '설명' } }, { chat: { who: '모든 선생님', desc: '설명' } }, { circular: edited });
    expect(texts!.tiles).toEqual({ chat: { who: '' } });
    const r = resolveGuide('circular', texts)!;
    expect(r.title).toBe('새 제목');
    expect(r.lines).toHaveLength(d.lines.length);
    expect(resolveGuide('chat', texts)!.title).toBe(guideDraft('chat').title);
  });

  it('빈 줄은 저장하지 않는다', () => {
    const d = guideDraft('rooms');
    expect(diffGuide('rooms', { ...d, lines: [...d.lines, { text: '   ' }] })).toBeUndefined();
  });

  it('탭 순서·이름을 얹고, 모르는 탭은 버리고 빠진 탭은 뒤에 붙인다', () => {
    const texts = { tabs: { duty: { order: ['table', 'zzz', 'notice', 'table'], names: { table: ' 전체 당번표 ', mine: '' } } } };
    const list = featureTabs('duty', texts);
    expect(list.map((t) => t.key)).toEqual(['table', 'notice', 'mine', 'requests', 'plan']);
    expect(list[0].name).toBe('전체 당번표');
    expect(list[2].name).toBe('내 당번');
    expect(firstTab('duty', texts)).toBe('table');
    expect(firstTab('duty', { tabs: { duty: { order: ['plan', 'mine'] } } }, { plan: false })).toBe('mine');
    expect(firstTab('lookup')).toBe('student');
  });

  it('탭: 기본과 같으면 저장하지 않고, 바꾼 것만 저장한다', () => {
    const def = FEATURE_TABS.rooms.map((d) => ({ key: d.key, name: d.name }));
    expect(diffTabs('rooms', def)).toBeUndefined();
    expect(diffTabs('rooms', [def[1], def[0], { ...def[2], name: '설정' }])).toEqual({ order: ['mine', 'book', 'setup'], names: { setup: '설정' } });
    expect(diffTabs('rooms', [def[0], { ...def[1], name: '  ' }, def[2]])).toBeUndefined();
  });

  it('R3H-2 아무것도 바꾸지 않은 탭은 어느 기능에서도 고친 것이 아니다(나중에 더한 탭을 끼워 보여도)', () => {
    Object.keys(FEATURE_TABS).forEach((f) => expect([f, diffTabs(f, featureTabs(f))]).toEqual([f, undefined]));
    // 예전에 저장된 같은 순서도 '고침'이 아니다
    const order = featureTabs('admin').map((t) => t.key);
    expect(diffTabs('admin', featureTabs('admin', { tabs: { admin: { order } } }))).toBeUndefined();
    expect(diffTabs('admin', featureTabs('admin').reverse())!.order).toEqual(order.slice().reverse());
  });

  it('맨 위 소개 글: 기본과 다를 때만 저장(비우기도 저장)', () => {
    const t = buildTexts({}, {}, {}, { intros: { circular: '', chat: '  채팅 소개  ', duty: '' } });
    expect(t).toEqual({ intros: { circular: '', chat: '채팅 소개' } });
    expect(featureIntro('circular', t)).toBe('');
    expect(featureIntro('circular')).not.toBe('');
    expect(featureIntro('chat', t)).toBe('채팅 소개');
  });
});

describe('담당자 지정 방식(1.70: 담당자 요청 없앰)', () => {
  it('안내에 없어진 담당자 요청·바로 허락이 남지 않는다', () => {
    const text = JSON.stringify({ GUIDES, FEATURE_TABS });
    expect(text).not.toMatch(/담당자 요청|바로 허락/);
  });
});

describe('없앤 담당자 요청 바로 허락 끄기', () => {
  it('설정이 없거나 하나라도 켜져 있으면 끄기가 필요하고, 모두 끔이면 필요 없다', () => {
    expect(needsRequestAutoOff({})).toBe(true);
    expect(needsRequestAutoOff({ requestAutoApprove: { training: false } })).toBe(true);
    expect(needsRequestAutoOff({ requestAutoApprove: { ...REQUEST_AUTO_OFF, duty: true } })).toBe(true);
    expect(needsRequestAutoOff({ requestAutoApprove: 'x' as unknown as { [k: string]: boolean } })).toBe(true);
    expect(needsRequestAutoOff({ requestAutoApprove: REQUEST_AUTO_OFF })).toBe(false);
  });
});
