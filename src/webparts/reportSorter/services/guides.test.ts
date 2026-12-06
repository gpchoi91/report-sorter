import { GUIDES, buildTexts, diffGuide, guideDraft, resolveGuide, richParts, visibleLines } from './guides';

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
});
