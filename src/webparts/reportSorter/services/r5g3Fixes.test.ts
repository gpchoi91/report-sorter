/**
 * 5회차 g3 고침 시험(가짜 토큰·가짜 저장소만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R4C-8·R4F-5 관리 화면 권한 확인은 동의 창 없이(silentScopes), 채널 권한은 단추를 누르자마자 받아 둠(askScopes)
 *  - R4U-3 Word를 못 만든 주는 기기에 남겨 앱을 다시 연 뒤에도 'Word만 다시 만들기'가 보임
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { Graph, silentScopes } from './graph';
import { CHANNEL_SCOPES, askChannelConsent } from './enrollment';
import { WORD_RETRY_KEY, markWordRetry, needsWordRetry } from './weeklyPlan';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/** scp만 들어 있는 가짜 토큰 */
const fakeToken = (scp: string): string => `x.${Buffer.from(JSON.stringify({ scp })).toString('base64')}.y`;

describe('채널 권한: 화면을 열기만 해서는 동의 창이 뜨지 않음(R4C-8·R4F-5)', () => {
  it('silentScopes로 부르면 getTokenFor(동의 창 허용)를 부르지 않고, 못 받으면 빈 목록', async () => {
    const asked: string[] = [];
    const g = new Graph({
      getToken: async () => fakeToken('User.Read'),
      getTokenFor: async () => {
        asked.push('popup');
        return fakeToken('ChannelMessage.Send');
      },
      getTokenSilentFor: async () => {
        asked.push('silent');
        throw new Error('consent_required');
      }
    });
    expect(await g.grantedScopes(silentScopes(CHANNEL_SCOPES))).toEqual([]);
    expect(asked).toEqual(['silent']);
  });

  it('이미 동의했으면 조용히 받은 토큰의 권한을 보임', async () => {
    const g = new Graph({
      getToken: async () => fakeToken('User.Read'),
      getTokenFor: async () => {
        throw new Error('부르면 안 됨');
      },
      getTokenSilentFor: async () => fakeToken('ChannelMessage.Send Team.ReadBasic.All')
    });
    expect(await g.grantedScopes(silentScopes(CHANNEL_SCOPES))).toEqual(['ChannelMessage.Send', 'Team.ReadBasic.All']);
  });

  it('채널 기능 단추: askChannelConsent는 채널 권한을 바로 청하고, 거절 오류는 그대로 화면에 넘김', async () => {
    const seen: string[][] = [];
    const g = new Graph({
      getToken: async () => 't',
      getTokenFor: async (s) => {
        seen.push(s);
        return 't';
      }
    });
    await askChannelConsent(g);
    expect(seen).toEqual([CHANNEL_SCOPES]);
    const no = new Graph({
      getToken: async () => 't',
      getTokenFor: async () => {
        throw Object.assign(new Error('관리자 승인이 필요합니다'), { plain: true });
      }
    });
    await expect(askChannelConsent(no)).rejects.toThrow('관리자 승인이 필요합니다');
  });

  it('동의 창을 띄울 수 없는 곳(SharePoint 웹파트)에서는 아무것도 하지 않음', async () => {
    let n = 0;
    const g = new Graph({
      getToken: async () => {
        n++;
        return 't';
      }
    });
    await askChannelConsent(g);
    expect(n).toBe(0);
  });
});

describe("'Word만 다시 만들기'는 앱을 다시 연 뒤에도(R4U-3)", () => {
  const mem = (): Pick<Storage, 'getItem' | 'setItem' | 'removeItem'> & { m: Record<string, string> } => {
    const m: Record<string, string> = {};
    return {
      m,
      getItem: (k) => (k in m ? m[k] : null),
      setItem: (k, v) => {
        m[k] = v;
      },
      removeItem: (k) => {
        delete m[k];
      }
    };
  };

  it('못 만든 주를 남기고, 만들면 지움', () => {
    const st = mem();
    const now = Date.parse('2026-12-15T09:00:00Z');
    expect(needsWordRetry('2026-12-14', st, now)).toBe(false);
    markWordRetry('2026-12-14', true, st, now);
    expect(needsWordRetry('2026-12-14', st, now + 60_000)).toBe(true);
    expect(needsWordRetry('2026-12-07', st, now)).toBe(false);
    markWordRetry('2026-12-14', false, st, now);
    expect(needsWordRetry('2026-12-14', st, now)).toBe(false);
    expect(st.m[WORD_RETRY_KEY]).toBeUndefined();
  });

  it('30일이 지났거나 깨진 기록은 무시', () => {
    const st = mem();
    const now = Date.parse('2026-12-15T09:00:00Z');
    markWordRetry('2026-11-02', true, st, now);
    expect(needsWordRetry('2026-11-02', st, now + 31 * 24 * 3600 * 1000)).toBe(false);
    st.m[WORD_RETRY_KEY] = '{깨짐';
    expect(needsWordRetry('2026-11-02', st, now)).toBe(false);
    expect(() => markWordRetry('2026-12-14', true, st, now)).not.toThrow();
    expect(needsWordRetry('2026-12-14', st, now)).toBe(true);
  });

  it('저장소를 못 쓰면 조용히 넘어감', () => {
    expect(needsWordRetry('2026-12-14', undefined)).toBe(false);
    expect(() => markWordRetry('2026-12-14', true, undefined)).not.toThrow();
  });
});
