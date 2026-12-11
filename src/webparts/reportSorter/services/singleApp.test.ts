/* eslint-disable @typescript-eslint/no-explicit-any */
import * as fs from 'fs';
import * as path from 'path';
import { belongsTo, SINGLE_APP_IDS, SINGLE_APPS, singleAppOf, singleLink } from './singleApp';
import { featureLink } from './enrollment';

describe('채팅 보내기 전용 앱(?app=chat)', () => {
  test('주소의 app 값 읽기', () => {
    expect(singleAppOf('?app=chat')).toBe('chat');
    expect(singleAppOf('?app=CHAT ')).toBe('chat');
    expect(singleAppOf('?feature=duty&app=chat')).toBe('chat');
    expect(singleAppOf('')).toBeUndefined();
    expect(singleAppOf('?app=admin')).toBeUndefined();
    expect(singleAppOf('?app=toString')).toBeUndefined();
    expect(singleAppOf('?app=__proto__')).toBeUndefined();
  });

  test('이 앱이 여는 기능', () => {
    expect(belongsTo('chat', 'chat')).toBe(true);
    expect(belongsTo('chat', 'circular')).toBe(true);
    expect(belongsTo('chat', 'survey')).toBe(false);
    expect(belongsTo('chat', 'admin')).toBe(false);
    expect(belongsTo('chat', '')).toBe(false);
  });

  test('바로가기 거르기: 채팅·투표·회람은 그대로, 다른 기능은 버림', () => {
    expect(singleLink('chat', 'chat:poll:3')).toBe('chat:poll:3');
    expect(singleLink('chat', 'circular:12')).toBe('circular:12');
    expect(singleLink('chat', 'chat')).toBe('chat');
    expect(singleLink('chat', 'today')).toBe('');
    expect(singleLink('chat', 'duty')).toBe('');
    expect(singleLink('chat', 'survey')).toBe('');
    expect(singleLink('chat', 'admin:x')).toBe('');
    expect(singleLink('chat', '')).toBe('');
    // 보통 앱은 건드리지 않음
    expect(singleLink(undefined, 'today')).toBe('today');
  });
});

describe('채팅 보내기 전용 앱: 더 많은 경우', () => {
  test('주소 값 예외', () => {
    expect(singleAppOf('app=chat')).toBe('chat');
    expect(singleAppOf('?app=chat&app=admin')).toBe('chat');
    expect(singleAppOf('?APP=chat')).toBeUndefined();
    expect(singleAppOf('?app=')).toBeUndefined();
    expect(singleAppOf('?app=%63hat')).toBe('chat');
  });
  test('이상한 기능 이름은 버림', () => {
    expect(belongsTo('chat', '__proto__')).toBe(false);
    expect(belongsTo('chat', 'toString')).toBe(false);
    expect(belongsTo('chat', 'upload')).toBe(false);
    expect(singleLink('chat', 'toString')).toBe('');
    expect(singleLink('chat', 'chat:')).toBe('chat:');
  });
  test('전용 앱 링크를 만들고 다시 열면 같은 투표·회람으로', () => {
    for (const arg of ['chat:poll:3', 'circular:12']) {
      // Teams 밖(웹 주소)
      const web = featureLink('https://x.github.io/report-sorter/?app=chat', arg)!;
      const u = new URL(web);
      expect(singleAppOf(u.search)).toBe('chat');
      expect(singleLink('chat', u.searchParams.get('feature') || '')).toBe(arg);
      // Teams 딥링크
      const deep = featureLink(`https://teams.microsoft.com/l/entity/${SINGLE_APP_IDS.production}/chatSend`, arg)!;
      const ctx = JSON.parse(new URL(deep).searchParams.get('context') || '{}');
      expect(singleLink('chat', ctx.subEntityId)).toBe(arg);
    }
  });
});

describe('채팅 보내기 Teams 앱 매니페스트(teams/chat-app, teams/chat-test-app)', () => {
  const root = path.join(__dirname, '../../../..');
  const read = (dir: string): any => JSON.parse(fs.readFileSync(path.join(root, 'teams', dir, 'manifest.json'), 'utf8'));
  const png = (dir: string, f: string): { w: number; h: number } => {
    const b = fs.readFileSync(path.join(root, 'teams', dir, f));
    return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
  };
  test.each([
    ['chat-app', SINGLE_APP_IDS.production, false],
    ['chat-test-app', SINGLE_APP_IDS.test, true]
  ])('%s', (dir, id, isTest) => {
    const m = read(dir as string);
    expect(m.id).toBe(id);
    expect(m.name.short.length).toBeLessThanOrEqual(30);
    expect(m.name.full.length).toBeLessThanOrEqual(100);
    expect(m.description.short.length).toBeLessThanOrEqual(80);
    expect(m.description.full.length).toBeLessThanOrEqual(4000);
    expect(m.accentColor).toMatch(/^#[0-9A-Fa-f]{6}$/);
    const tab = m.staticTabs[0];
    expect(tab.entityId).toBe(SINGLE_APPS.chat.entityId);
    const u = new URL(tab.contentUrl);
    expect(m.validDomains).toContain(u.hostname);
    expect(singleAppOf(u.search)).toBe('chat');
    expect(u.pathname.indexOf('/staging/') >= 0).toBe(isTest);
    expect(m.name.short.indexOf(SINGLE_APPS.chat.app)).toBe(0);
    expect(tab.websiteUrl).toBe(tab.contentUrl);
    expect(m.version).toMatch(/^\d+\.\d+\.\d+$/);
    expect(png(dir as string, m.icons.color)).toEqual({ w: 192, h: 192 });
    expect(png(dir as string, m.icons.outline)).toEqual({ w: 32, h: 32 });
    // zip에는 이 세 파일만(폴더째 묶거나 다른 파일이 섞이지 않게)
    expect(fs.readdirSync(path.join(root, 'teams', dir as string)).sort()).toEqual(['color.png', 'manifest.json', 'outline.png']);
  });
  test('운영·테스트·편의 기능 앱 id가 모두 다름', () => {
    const ids = [read('chat-app').id, read('chat-test-app').id, read('test-app').id, '92f5d9ee-09a7-4bf6-8dc9-db72b1b07c45'];
    expect(new Set(ids).size).toBe(4);
  });
});
