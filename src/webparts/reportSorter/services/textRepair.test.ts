import { repairDeep, repairMojibake, strictUtf8 } from './textRepair';

/** 시험용: 글자를 UTF-8로 적고 ISO-8859-1(또는 1252)로 잘못 읽은 모양을 만든다 */
function latin1Mojibake(s: string, cp1252 = false): string {
  const bytes = Array.from(Buffer.from(s, 'utf8'));
  return bytes
    .map((b) => {
      if (cp1252) {
        const map: { [b: number]: string } = { 0x80: '€', 0x8c: 'Œ', 0x9c: 'œ', 0x94: '”', 0x84: '„', 0x89: '‰' };
        if (map[b]) return map[b];
      }
      return String.fromCharCode(b);
    })
    .join('');
}

describe('깨진 한글 되살리기(실행기 기록)', () => {
  it('한 번 깨진 글자를 되돌린다', () => {
    const bad = latin1Mojibake('가나다');
    expect(bad).not.toBe('가나다');
    expect(repairMojibake(bad)).toBe('가나다');
  });
  it('두 번 깨진 글자도 되돌리고, 숫자·한글이 섞인 줄은 깨진 덩어리만 바꾼다', () => {
    const twice = latin1Mojibake(latin1Mojibake('가나다'));
    expect(repairMojibake(twice)).toBe('가나다');
    const line = `넣음 10430 ${twice}30 / 뺌 없음`;
    expect(repairMojibake(line)).toBe('넣음 10430 가나다30 / 뺌 없음');
    expect(repairMojibake(`20101 ${latin1Mojibake('라마바')}, 20102 사아`)).toBe('20101 라마바, 20102 사아');
  });
  it('1252로 읽힌 모양도 되돌린다', () => {
    expect(repairMojibake(latin1Mojibake('가힣', true))).toBe('가힣');
  });
  it('정상 글자는 그대로', () => {
    ['가나다', '20101 가나다', 'café au lait', '© 2026', 'ÄÖÜ', '', 'abc'].forEach((s) => expect(repairMojibake(s)).toBe(s));
  });
  it('엄격한 UTF-8 읽기: 틀린 바이트는 undefined', () => {
    expect(strictUtf8([0xea, 0xb0, 0x80])).toBe('가');
    expect(strictUtf8([0xea, 0xb0])).toBeUndefined();
    expect(strictUtf8([0xc0, 0x80])).toBeUndefined();
    expect(strictUtf8([0xe9])).toBeUndefined();
  });
  it('결과 객체 안 글자를 모두 고친다(기록 줄)', () => {
    const r = repairDeep({ ok: true, n: 3, history: [{ at: '2026-03-02T01:00:00Z', added: [`10101 ${latin1Mojibake(latin1Mojibake('가나다'))}`], removed: [] }] });
    expect(r.history[0].added[0]).toBe('10101 가나다');
    expect(r.n).toBe(3);
    expect(r.ok).toBe(true);
  });
});
