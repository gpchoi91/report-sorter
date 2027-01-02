/**
 * 누르는 곳을 키우는 규칙이 부품의 모양을 깨지 않는지(2.4.41).
 * 부서 공간 설정의 스위치가 네모로 찌그러진 일: 여러 부품이 섞여 드는 상자(.groupRow)의 모든 button을 44px로 키워 스위치와 고르는 칸의 단추까지 커졌다.
 */
import * as fs from 'fs';
import * as path from 'path';

const dir = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
const scss = fs.readFileSync(path.join(dir, 'ReportSorter.module.scss'), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '');

/** 이 글로 시작하는 @media 묶음의 안쪽 글을 모두 */
const blocks = (head: string): string[] => {
  const out: string[] = [];
  for (let at = scss.indexOf(head); at >= 0; at = scss.indexOf(head, at + 1)) {
    let depth = 0;
    const from = scss.indexOf('{', at);
    for (let i = from; i < scss.length; i++) {
      if (scss[i] === '{') depth++;
      if (scss[i] === '}' && !--depth) {
        out.push(scss.slice(from + 1, i));
        break;
      }
    }
  }
  return out;
};
const touch = blocks('@media (max-width: 900px), (any-pointer: coarse)').join('\n');
const mouse = blocks('@media (min-width: 901px) and (not (any-pointer: coarse))').join('\n');

describe('누르는 곳을 키우는 규칙과 부품 모양', () => {
  it('손가락 화면 규칙과 마우스 화면 규칙을 찾는다', () => {
    expect(touch).toContain('min-height: 44px');
    expect(mouse).toContain('min-height: 28px');
  });

  it("'상자 안의 모든 button'을 키우는 규칙은 그 단추만 담는 상자에만 쓴다(스위치·고르는 칸이 함께 드는 상자에는 안 씀)", () => {
    const only = ['segment', 'viewSwitch', 'seg', 'chips', 'pickChips', 'groupChip', 'roomPick', 'gradeChips', 'kindRow', 'reqChips', 'nameGrid', 'wpSymTabs', 'wpAiChips', 'seatPickList', 'seatStepper', 'selChip', 'attItem', 'ceEmoji'];
    const used = Array.from(new Set(((touch + mouse).match(/\.[A-Za-z]+ button\b(?!\.)/g) || []).map((s) => s.slice(1, -7))));
    expect(used.filter((c) => only.indexOf(c) < 0)).toEqual([]);
    expect(used).toContain('segment');
  });

  it('스위치는 크기를 바꾸지 않고 눌리는 범위만 넓힌다', () => {
    const rules = touch.match(/:global\(\.ms-Toggle-background\)\s*{[^{}]*(?:{[^{}]*}[^{}]*)*}/g) || [];
    expect(rules.length).toBe(2); // 앱 안, 앱 바깥 층에 뜨는 창
    rules.forEach((r) => {
      expect(r).toContain('inset: -13px');
      expect(r).not.toMatch(/height|width|padding/);
    });
  });

  it('줄이 바뀌는 고르는 칸은 높이를 못 박는 규칙에서 빠진다(글이 잘리지 않게 rsWrap 표시)', () => {
    expect(touch).toContain(':global(.ms-Dropdown-title):not(:global(.rsWrap))');
    const bad: string[] = [];
    fs.readdirSync(dir)
      .filter((f) => /\.tsx$/.test(f) && !/\.test\.tsx$/.test(f))
      .forEach((f) => {
        const src = fs.readFileSync(path.join(dir, f), 'utf8');
        (src.match(/title: (?:\[[^\]]*\]|{[^}]*})/g) || []).forEach((t) => {
          if (/height: 'auto'/.test(t) && !/'rsWrap'/.test(t)) bad.push(`${f}: ${t}`);
        });
      });
    expect(bad).toEqual([]);
  });

  it('적어서 고르는 칸은 바탕도 둥글고, 펼침 단추가 칸 밖으로 나가지 않는다', () => {
    expect(scss).toMatch(/:global\(\.ms-ComboBox\) { border-radius: 14px; }/);
    expect(touch).toMatch(/:global\(\.ms-ComboBox\) :global\(\.ms-Button\) { top: 0; right: 0;/);
  });

  it('파란 주 단추의 글은 흰색이다(.folderBtn의 글자 색에 지지 않게)', () => {
    expect(scss).toMatch(/\.wpPrimary\.wpPrimary {[^}]*color: #fff !important/);
  });
});
