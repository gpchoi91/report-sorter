import * as fs from 'fs';
import * as path from 'path';

const read = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');

describe('우리 반 › 보고서 › 학생별 제출 현황: 보고서가 많으면 옆으로 밀어 본다', () => {
  it('보고서 칸 폭을 정해 두고, 많을 때만 화면 높이 안에 두는 상자를 쓴다', () => {
    const view = read('HomeroomView.tsx');
    expect(view).toContain('{styles.submitTable}');
    expect(view).toContain("shown.length > 3 ? styles.submitWrap : ''");
    const css = read('ReportSorter.module.scss');
    const block = css.slice(css.indexOf('.table.submitTable {'), css.indexOf('.submitWrap .submitTable thead th.sticky'));
    expect(block).toMatch(/min-width: 150px/);
    expect(block).toMatch(/overflow: auto/);
  });

  it('우리 반 › 봉사활동 › 학생별 표도 같은 방식을 쓴다', () => {
    const view = read('MyClassVolunteer.tsx');
    expect(view).toContain('${styles.submitTable} ${styles.volMatrix}');
    expect(view).toContain("acts.length > 3 ? styles.submitWrap : ''");
    expect(view).toContain('<th className={styles.sticky}>번호 이름</th>');
    expect(read('ReportSorter.module.scss')).toMatch(/\.table\.submitTable\.volMatrix \{[\s\S]*?min-width: 112px/);
  });
});
