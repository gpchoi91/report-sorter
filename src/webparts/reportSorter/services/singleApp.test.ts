import { belongsTo, singleAppOf, singleLink } from './singleApp';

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
