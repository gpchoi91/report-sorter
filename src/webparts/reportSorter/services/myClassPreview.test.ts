import * as fs from 'fs';
import * as path from 'path';

// 1.70.0 우리 반 채팅 미리 보기: 미리 보기와 실제로 보내는 글이 같은 함수에서 나와야 한다(어긋나지 않게)
const read = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');

describe('우리 반 채팅 미리 보기', () => {
  const notify = read('MyClassNotify.tsx');
  const view = read('MyClassView.tsx');
  const comp = read('MyClassPreview.tsx');
  it('출결 알림: 보내기와 미리 보기가 같은 htmlFor', () => {
    // 보낼 때 받는 분마다 htmlFor로 글을 정해 두고(list), 그 글 그대로 보낸다(못 보낸 분께 다시 보낼 때도 같은 글, C-3)
    expect(notify).toMatch(/list: todo\.map\(\(t\) => \(\{ t, html: htmlFor\(t\) \}\)\)/);
    expect(notify).toMatch(/sendOneOnOne\(data\.me\.id, f\.t\.id, f\.html\)/);
    expect(notify).toMatch(/<ChatPreview[^>]*items=\{todo\.map\(\(t\) => \(\{ key: t\.id, name: t\.name, html: htmlFor\(t\) \}\)\)\}/);
    // 보낼 글을 직접 만드는 곳은 htmlFor 한 곳뿐
    expect(notify.match(/attendHtml\(/g) || []).toHaveLength(1);
  });
  it('전출·전학: 세특 마감일은 보내는 글(htmlFor)에 들어가고, 날짜가 지나면 보내기·미리 보기를 막는다', () => {
    expect(notify).toMatch(/setukDue: withSetuk \? setukDue : undefined/);
    expect(notify).toMatch(/disabled=\{!!busy \|\| !todo\.length \|\| noPeriod \|\| badDue\}/);
    expect(notify).toMatch(/!badDue && <ChatPreview/);
  });
  it('채팅 보내기: 보내는 글(chatHtml)과 미리 보기가 같고, 학생에게는 "학생"으로', () => {
    expect(view).toMatch(/const html = chatHtml;/);
    expect(view).toMatch(/html: chatHtml/);
    expect(view).toMatch(/student=\{target === 'student'\}/);
  });
  it('미리 보기는 safeChatHtml로 그리고, 고르기 칸은 AppComboBox', () => {
    expect(comp).toMatch(/safeChatHtml\(cur\.html\)/);
    expect(comp).toMatch(/<AppComboBox/);
    expect(comp).not.toMatch(/<ComboBox|<Dropdown/);
  });
});

describe('반 전체 세특 요청 탭 빼기(1.70.0 사용자 정정)', () => {
  it('세특 요청·받은 세특 요청 탭과 파일이 없다', () => {
    const dir = path.join(__dirname, '../../../../src/webparts/reportSorter');
    expect(fs.existsSync(path.join(dir, 'components/MyClassSetuk.tsx'))).toBe(false);
    expect(fs.existsSync(path.join(dir, 'services/setuk.ts'))).toBe(false);
    const view = read('MyClassView.tsx');
    expect(view).not.toMatch(/'setuk'|'inbox'/);
  });
});
