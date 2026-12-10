import { isSub, parentOf, subTabState, SUB_FEATURES } from './subFeatures';
import { DEFAULT_FEATURE, featureState, IAppSettings } from './config';
import { FEATURE_TABS, featureTabs, firstTab } from './guides';

const settings = (features?: IAppSettings['features']): IAppSettings => ({ features } as IAppSettings);

describe('다른 기능 안 탭(회람 확인·설문 결과 모으기, 1.81)', () => {
  it('예전 바로가기·세션 값은 부모 기능으로', () => {
    expect(parentOf('circular')).toBe('chat');
    expect(parentOf('survey')).toBe('upload');
    expect(parentOf('chat')).toBe('chat');
    expect(parentOf('')).toBe('');
    // Object 기본 이름이 탭 기능으로 잡히지 않게
    expect(isSub('toString')).toBe(false);
    expect(isSub('constructor')).toBe(false);
  });

  it('부모 기능 탭 목록에 그 탭이 있고, 회람 확인은 1:1 대화와 투표 사이', () => {
    Object.keys(SUB_FEATURES).forEach((k) => {
      const { parent, tab } = SUB_FEATURES[k];
      expect(FEATURE_TABS[parent].some((t) => t.key === tab)).toBe(true);
    });
    expect(featureTabs('chat').map((t) => t.key)).toEqual(['bulk', 'direct', 'circular', 'poll']);
    expect(featureTabs('upload').map((t) => t.key)).toEqual(['upload', 'history', 'survey']);
  });

  it('관리자가 예전에 탭 순서를 정해 둔 경우에도 회람 확인은 1:1 대화 바로 뒤에 들어감', () => {
    const t = featureTabs('chat', { tabs: { chat: { order: ['poll', 'direct', 'bulk'] } } });
    expect(t.map((x) => x.key)).toEqual(['poll', 'direct', 'circular', 'bulk']);
    expect(featureTabs('chat', { tabs: { chat: { order: ['bulk', 'direct', 'poll'] } } }).map((x) => x.key)).toEqual(['bulk', 'direct', 'circular', 'poll']);
    expect(featureTabs('upload', { tabs: { upload: { order: ['history', 'upload'] } } }).map((x) => x.key)).toEqual(['history', 'upload', 'survey']);
    // 저장 순서에 1:1 대화도 없으면 다른 빠진 탭처럼 뒤에
    expect(featureTabs('chat', { tabs: { chat: { order: ['poll', 'bulk'] } } }).map((x) => x.key)).toEqual(['poll', 'bulk', 'direct', 'circular']);
  });

  it('숨긴 탭은 첫 탭이 되지 않음', () => {
    const texts = { tabs: { upload: { order: ['survey', 'upload', 'history'] } } };
    expect(firstTab('upload', texts, { survey: false })).toBe('upload');
    expect(firstTab('upload', texts, { survey: true })).toBe('survey');
  });

  it('상태: 기본(숨김)은 관리자만 열고 선생님께는 탭 없음', () => {
    expect(DEFAULT_FEATURE.circular).toBeTruthy();
    const st = featureState(settings(), 'circular');
    expect(subTabState(st, false).state).toBe('hidden');
    expect(subTabState(st, true).state).toBe('open');
  });

  it('상태: 모두 사용·점검 중(안내 문구)·관리자·담당자·깨진 값', () => {
    expect(subTabState(featureState(settings({ survey: { mode: 'all' } }), 'survey'), false)).toEqual({ state: 'open' });
    expect(subTabState(featureState(settings({ survey: { mode: 'admin', note: '내일 엽니다' } }), 'survey'), false)).toEqual({ state: 'paused', note: '내일 엽니다' });
    expect(subTabState(featureState(settings({ survey: { mode: 'admin', hide: true } }), 'survey'), false).state).toBe('hidden');
    expect(subTabState(featureState(settings({ survey: { mode: 'managers' } }), 'survey'), false).state).toBe('hidden');
    expect(subTabState(featureState(settings({ survey: { mode: 'managers' } }), 'survey'), true).state).toBe('open');
    // 손으로 고치다 깨진 값은 기본(숨김)
    expect(subTabState(featureState(settings({ survey: {} as never }), 'survey'), false).state).toBe('hidden');
    // 예전 '끔'은 관리자만(점검 중)
    expect(subTabState(featureState(settings({ circular: { mode: 'off' } }), 'circular'), false).state).toBe('paused');
  });
});
