import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { GraphError, friendlyError } from './graph';
import { IStoreLocation } from './store';
import {
  PRIMARY_PW_FILE,
  PRIMARY_PW_TEMP,
  IPwGraph,
  hidePassword,
  legacyPwFailText,
  legacyPwNote,
  loadPrimaryPasswordInfo,
  writePrimaryPasswordFile
} from './primaryPassword';
import { NEW_DOMAIN_HEADER, ICenterOp, runnerCenterCall, withoutAppHeaders } from './graphRunner';
import { graphRunbookScript } from './graphRunbook';
import { CenterCall, ICDeps, ICHistory, createCenterUsers, isPartialList, loadDeletedGroups, runnerRefusedText, unbiasedPick } from './m365Center';
import { newDomainChoices } from '../components/M365Create';
import { cleanTenantOverride } from './spOverrideClean';

// 3회차 g6: 대표 비밀번호 바꿔 쓰기 차례, 새 도메인, 낮음 항목(시험용 주소만, 실제 이름 없음)

// 테스트 환경(jsdom)에는 TextEncoder가 없다
const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/** 폴더 하나를 흉내 내는 가짜 드라이브(파일 이름 → 내용·id) */
// eslint-disable-next-line @typescript-eslint/explicit-function-return-type
function fakeDrive(o: { noPermanent?: boolean; failRename?: boolean; badReadback?: boolean } = {}) {
  const files: { [rel: string]: { id: string; text: string } } = {};
  const log: string[] = [];
  let n = 0;
  const byId = (id: string): string | undefined => Object.keys(files).filter((k) => files[k].id === id)[0];
  const buf = (t: string): ArrayBuffer => {
    // 시험 환경의 ArrayBuffer로 옮겨 담는다(Node 쪽 버퍼는 instanceof ArrayBuffer가 거짓)
    const b = new TextEncoder().encode(t);
    const ab = new ArrayBuffer(b.length);
    new Uint8Array(ab).set(b);
    return ab;
  };
  const g = {
    log,
    files,
    childAt: async (_d: string, _f: string, rel: string) => (files[rel] ? { id: files[rel].id, name: rel } : undefined),
    getItemByPath: async () => undefined,
    download: async () => {
      throw new GraphError(404, 'nf');
    },
    upload: async () => {
      throw new Error('x');
    },
    downloadAt: async (_d: string, _f: string, rel: string) => {
      log.push(`read ${rel}`);
      if (!files[rel]) throw new GraphError(404, 'nf');
      if (o.badReadback && rel === PRIMARY_PW_TEMP) return buf('{"v":2,"pw":"rs1:@@"}');
      return buf(files[rel].text);
    },
    uploadAt: async (_d: string, _f: string, rel: string, data: ArrayBuffer) => {
      log.push(`write ${rel}`);
      files[rel] = { id: files[rel] ? files[rel].id : `id${++n}`, text: new TextDecoder().decode(data) };
      return { id: files[rel].id };
    },
    call: async (m: string, p: string, b?: unknown) => {
      const id = /\/items\/([^/]+)/.exec(p)![1];
      const rel = byId(id);
      if (m === 'POST' && /\/permanentDelete$/.test(p)) {
        log.push(`permanentDelete ${rel}`);
        if (o.noPermanent) throw new GraphError(400, 'invalidRequest');
        if (rel) delete files[rel];
        return undefined;
      }
      if (m === 'DELETE') {
        log.push(`delete ${rel}`);
        if (rel) delete files[rel];
        return undefined;
      }
      if (m === 'PATCH') {
        log.push(`rename ${rel}`);
        if (o.failRename) throw new GraphError(503, 'busy');
        const name = (b as { name: string }).name;
        const to = PRIMARY_PW_FILE.replace(/[^/]+$/, name);
        files[to] = files[rel!];
        delete files[rel!];
        return undefined;
      }
      throw new Error(`모르는 요청 ${m} ${p}`);
    }
  };
  return g;
}
const loc: IStoreLocation = { driveId: 'd', folderId: 'f' };
const asPw = (g: ReturnType<typeof fakeDrive>): IPwGraph => g as unknown as IPwGraph;
const legacy = (pw: string): string => JSON.stringify({ password: pw, by: '관리자' });

describe('R2C-6·R2F-13 예전 글자 그대로 대표 비밀번호: 새 파일을 먼저 쓰고 확인한 뒤 예전 파일을 지운다', () => {
  it('새로 쓰는 중 파일에 쓰고 → 다시 읽어 확인 → 예전 파일은 휴지통을 거치지 않고 지움 → 이름 바꾸기', async () => {
    const g = fakeDrive();
    g.files[PRIMARY_PW_FILE] = { id: 'old', text: legacy('Old!pass1') };
    const r = await writePrimaryPasswordFile(asPw(g), loc, 'Old!pass1', '관리자', '2026-12-14T00:00:00Z');
    expect(r).toEqual({ converted: true });
    const order = g.log.filter((x) => !/^read/.test(x) || /새로 쓰는 중/.test(x));
    expect(order).toEqual([`write ${PRIMARY_PW_TEMP}`, `read ${PRIMARY_PW_TEMP}`, `permanentDelete ${PRIMARY_PW_FILE}`, `rename ${PRIMARY_PW_TEMP}`]);
    expect(Object.keys(g.files)).toEqual([PRIMARY_PW_FILE]);
    expect(g.files[PRIMARY_PW_FILE].text).not.toContain('Old!pass1');
    expect(JSON.parse(g.files[PRIMARY_PW_FILE].text).pw).toBe(hidePassword('Old!pass1'));
    expect(legacyPwNote(r)).toMatch(/휴지통을 거치지 않고/);
  });
  it('휴지통을 거치지 않는 지우기가 막히면 보통 지우기로 지우고, 휴지통을 비우라고 안내한다', async () => {
    const g = fakeDrive({ noPermanent: true });
    g.files[PRIMARY_PW_FILE] = { id: 'old', text: legacy('Old!pass1') };
    const r = await writePrimaryPasswordFile(asPw(g), loc, 'New!pass2', '관리자', '2026-12-14T00:00:00Z');
    expect(r).toEqual({ converted: true, inRecycleBin: true });
    expect(g.log).toContain(`delete ${PRIMARY_PW_FILE}`);
    expect(legacyPwNote(r)).toMatch(/두 번째 단계 휴지통/);
    expect((await loadPrimaryPasswordInfo(g as never, loc))!.password).toBe('New!pass2');
  });
  it('새 파일을 다시 읽어 확인하지 못하면 예전 파일을 지우지 않는다(값을 잃지 않음)', async () => {
    const g = fakeDrive({ badReadback: true });
    g.files[PRIMARY_PW_FILE] = { id: 'old', text: legacy('Old!pass1') };
    await expect(writePrimaryPasswordFile(asPw(g), loc, 'Old!pass1', '관리자', 'x')).rejects.toThrow(/예전 파일을 그대로/);
    expect(g.files[PRIMARY_PW_FILE].text).toContain('Old!pass1');
    expect(g.log.some((x) => /delete|permanent/i.test(x))).toBe(false);
  });
  it('이름 바꾸기에서 멈춰도 새로 쓰는 중 파일을 대신 읽고, 다음 저장이 치운다', async () => {
    const g = fakeDrive({ failRename: true });
    g.files[PRIMARY_PW_FILE] = { id: 'old', text: legacy('Old!pass1') };
    await expect(writePrimaryPasswordFile(asPw(g), loc, 'Old!pass1', '관리자', 'x')).rejects.toMatchObject({ status: 503 });
    expect(g.files[PRIMARY_PW_FILE]).toBeUndefined();
    const info = await loadPrimaryPasswordInfo(g as never, loc);
    expect(info && info.password).toBe('Old!pass1');
    expect(info && info.legacy).toBeUndefined();
    // 다음 저장(예전 모양 아님): 원래 이름에 쓰고 남은 파일은 치움
    const g2 = g as ReturnType<typeof fakeDrive>;
    const r = await writePrimaryPasswordFile(asPw(g2), loc, 'New!pass2', '관리자', 'y');
    expect(r).toEqual({});
    expect(Object.keys(g2.files)).toEqual([PRIMARY_PW_FILE]);
  });
  it('예전 모양이 아니면 그냥 덮어쓴다(지우지 않음)', async () => {
    const g = fakeDrive();
    g.files[PRIMARY_PW_FILE] = { id: 'cur', text: JSON.stringify({ v: 2, pw: hidePassword('A!bcdefg1') }) };
    expect(await writePrimaryPasswordFile(asPw(g), loc, 'B!bcdefg2', '관리자', 'x')).toEqual({});
    expect(g.log.filter((x) => !/^read/.test(x))).toEqual([`write ${PRIMARY_PW_FILE}`]);
    expect(g.files[PRIMARY_PW_FILE].id).toBe('cur');
    expect(legacyPwNote({})).toBe('');
  });
  it('R2U-21 고치기 실패 글: 바꾸기 단추 이름, 쉬운 까닭(영어 원문 없음)', () => {
    const t = legacyPwFailText(new GraphError(429, 'Too Many Requests'));
    expect(t).toContain("'바꾸기'로 다시 저장해 주세요");
    expect(t).toContain('파일에서 바로 읽히지 않는 모양');
    expect(t).not.toContain('가린 모양');
    expect(t).not.toContain('Too Many');
    expect(t).toContain(`(까닭: ${friendlyError(new GraphError(429, 'x'))})`);
  });
});

describe('R2C-21·R2F-16 처음 쓰는 확인된 도메인: 관리자가 확인하면 실행기가 받는다', () => {
  it('실행기: 아직 쓰는 계정이 없는 도메인은 요청의 nd가 그 도메인일 때만 허용', () => {
    const ps = graphRunbookScript();
    const at = ps.indexOf('function Upn-Guard(');
    const fn = ps.slice(at, ps.indexOf('\nfunction ', at + 10));
    expect(fn).toContain('[string]$newOk');
    expect(fn).toContain("if ($why -eq $NEW_DOMAIN_WHY -and $newOk -and (Low $newOk) -eq $d) { return '' }");
    expect(ps).toContain("$NEW_DOMAIN_WHY = 'no account uses this domain yet'");
    expect(ps).toContain('return (Upn-Guard ([string]$b.userPrincipalName) ([string]$o.nd))');
    // 확인 안 된 도메인·다른 테넌트 도메인은 그대로 거절
    expect(ps).toContain("$why = 'domain not verified'");
  });
  it('실행기로 보낼 때 새 도메인 확인 머리글은 계정 만들기 요청의 nd로, Graph에는 보내지 않는다', async () => {
    const sent: ICenterOp[][] = [];
    const reads: (Record<string, string> | undefined)[] = [];
    const call = runnerCenterCall(
      async <T,>(_m: string, _p: string, _b?: unknown, h?: Record<string, string>): Promise<T> => {
        reads.push(h);
        return {} as T;
      },
      {
        gatherMs: 0,
        setTimer: (fn) => fn(),
        run: async (ops) => {
          sent.push(ops);
          return ops.map((_, i) => ({ i, s: 201, b: { id: 'u' } }));
        },
        makeError: (s, m) => Object.assign(new Error(m), { status: s })
      }
    );
    await call('POST', '/users', { userPrincipalName: 'a@new.kr' }, { [NEW_DOMAIN_HEADER]: 'New.kr' });
    await call('GET', '/users?$top=1', undefined, { ConsistencyLevel: 'eventual', [NEW_DOMAIN_HEADER]: 'x' });
    await call('PATCH', '/users/1', { department: 'x' }, { [NEW_DOMAIN_HEADER]: 'new.kr' });
    expect(sent[0][0].nd).toBe('new.kr');
    expect(sent[1][0].nd).toBeUndefined();
    expect(reads[0]).toEqual({ ConsistencyLevel: 'eventual' });
    expect(withoutAppHeaders({ [NEW_DOMAIN_HEADER.toUpperCase()]: 'a' })).toBeUndefined();
    expect(withoutAppHeaders(undefined)).toBeUndefined();
  });
  it('계정 만들기: 새 도메인 확인이 있을 때만 머리글을 붙인다', async () => {
    const heads: (Record<string, string> | undefined)[] = [];
    let hist: ICHistory | undefined;
    const d: ICDeps = {
      me: { id: 'me', name: '관리자', mail: 'me@school.kr' },
      test: false,
      now: () => new Date('2026-12-14T01:00:00Z'),
      sleep: async () => undefined,
      loadHistory: async () => hist,
      saveHistory: async (h) => {
        hist = JSON.parse(JSON.stringify(h));
      },
      call: (async (m: string, p: string, b?: unknown, h?: Record<string, string>) => {
        if (m === 'POST' && p === '/users') {
          heads.push(h);
          return { id: 'new-' + (b as { userPrincipalName: string }).userPrincipalName };
        }
        return {};
      }) as CenterCall
    };
    const base = { domain: 'new.kr', licenses: [], groups: [], password: { mode: 'random' as const, force: true } };
    await createCenterUsers(d, [{ name: '가', local: 'ga' }], { ...base, newDomain: true }, { groups: {}, skus: [] });
    await createCenterUsers(d, [{ name: '나', local: 'na' }], base, { groups: {}, skus: [] });
    expect(heads[0]).toEqual({ [NEW_DOMAIN_HEADER]: 'new.kr' });
    expect(heads[1]).toBeUndefined();
  });
  it('고를 수 있는 새 도메인: 확인됐고 아직 안 쓰는 것만', () => {
    expect(
      newDomainChoices(
        [
          { id: 'school.kr', isVerified: true },
          { id: 'New.school.kr', isVerified: true },
          { id: 'wait.kr', isVerified: false },
          { id: 'x.onmicrosoft.com', isVerified: true },
          { id: 'bad domain', isVerified: true },
          {}
        ],
        ['school.kr']
      )
    ).toEqual(['new.school.kr']);
  });
  it('실행기가 막은 까닭을 쉬운 말로(영어 원문 없음)', () => {
    const t = runnerRefusedText('runner refused: no account uses this domain yet');
    expect(t).toContain('새 도메인으로 처음 만듭니다');
    expect(t).not.toMatch(/no account/);
    expect(runnerRefusedText('runner refused: domain not verified')).toMatch(/확인\(인증\)되지 않은/);
    expect(runnerRefusedText('runner refused: domain not in this tenant')).toMatch(/없는 도메인/);
    expect(runnerRefusedText('runner refused: bad userPrincipalName')).toMatch(/주소 모양/);
  });
});

describe('E-40·E-43·E-45 낮음 항목', () => {
  it('E-40 지운 그룹이 한도(10쪽)를 넘으면 일부만 읽었다고 표시', async () => {
    let n = 0;
    const call = (async () => ({ value: [{ id: `g${++n}`, displayName: 'x' }], '@odata.nextLink': 'next' })) as unknown as CenterCall;
    const list = await loadDeletedGroups(call);
    expect(list).toHaveLength(10);
    expect(isPartialList(list)).toBe(true);
    const done = await loadDeletedGroups((async () => ({ value: [] })) as unknown as CenterCall);
    expect(isPartialList(done)).toBe(false);
    // 표시는 JSON에 섞이지 않는다
    expect(JSON.stringify(list)).not.toContain('Partial');
  });
  it('E-43 나머지 치우침이 생기는 큰 값은 버리고 다시 뽑는다', () => {
    const vals = [0xffffffff, 0xfffffffe, 7];
    let i = 0;
    expect(unbiasedPick(10, () => vals[i++])).toBe(7);
    expect(i).toBe(3);
    expect(unbiasedPick(1, () => 5)).toBe(0);
    expect(() => unbiasedPick(0, () => 1)).toThrow();
  });
  it('E-45 테넌트 속성: 아는 칸·알맞은 모양만', () => {
    expect(
      cleanTenantOverride({
        siteUrl: 'https://school.sharepoint.com/sites/a',
        rosterSiteUrl: 'https://evil.example.com/x',
        rootFolder: '폴더',
        feedbackEmail: 'not-mail',
        teacherGroupMail: 'teachers@school.kr',
        classChangeManagers: ['가', 'b@school.kr'],
        enrollFileUrl: '',
        unknown: 'x',
        homeroomSheet: 3
      })
    ).toEqual({
      siteUrl: 'https://school.sharepoint.com/sites/a',
      rootFolder: '폴더',
      teacherGroupMail: 'teachers@school.kr',
      classChangeManagers: ['가', 'b@school.kr'],
      enrollFileUrl: ''
    });
    expect(cleanTenantOverride(null)).toEqual({});
    expect(cleanTenantOverride([1])).toEqual({});
    expect(cleanTenantOverride({ classChangeManagers: [1] })).toEqual({});
    expect(cleanTenantOverride({ rootFolder: 'a'.repeat(500) })).toEqual({});
  });
});
