import * as fs from 'fs';
import * as path from 'path';

/** 화면 규칙: 이름 목록이 잘리지 않게 ComboBox는 components/Combo.tsx의 AppComboBox만 쓴다(사용자 요청 2026-12-07). */
const COMPONENTS = path.join(__dirname, '../../../../src/webparts/reportSorter/components');

describe('화면 규칙', () => {
  it('Fluent ComboBox를 바로 쓰지 않는다(AppComboBox 사용)', () => {
    const files = fs.readdirSync(COMPONENTS).filter((f) => f.endsWith('.tsx') && f !== 'Combo.tsx');
    expect(files.length).toBeGreaterThan(5);
    const bad = files.filter((f) => /<ComboBox[\s>]/.test(fs.readFileSync(path.join(COMPONENTS, f), 'utf8')));
    expect(bad).toEqual([]);
  });
});
