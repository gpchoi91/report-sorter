import { ExamSender } from './examSend';
import { Graph } from './graph';
import { IAppConfig } from './config';

/** 감독배정표 올리기·권한(D-21·D-22): 실제 요청 없이 부르는 차례만 본다 */
describe('[2회차] ExamSender 감독배정표 파일', () => {
  const file = { id: 'i1', driveId: 'd1', name: 'a.xlsx', webUrl: 'https://x/a.xlsx', eTag: '"{A},1"' };

  const make = (o: { failAdd?: boolean; bindings?: number[]; remove404?: boolean } = {}): { s: ExamSender; log: string[] } => {
    const log: string[] = [];
    const g = {
      call: async (method: string, path: string) => {
        log.push(`${method} ${path}`);
        if (path.indexOf('sharepointIds') >= 0) return { sharepointIds: { listId: 'L', listItemId: '7', siteUrl: 'https://s' } };
        if (path.indexOf('filesFolder') >= 0) return { id: 'f', parentReference: { driveId: 'd' } };
        return {};
      },
      uploadIn: async (_d: string, _f: string, rel: string, _data: ArrayBuffer, conflict: string) => {
        log.push(`upload ${rel} ${conflict}`);
        return { id: 'n', name: rel, webUrl: 'https://x/n', eTag: '"{N},1"' };
      },
      sp: async (_site: string, method: string, path: string) => {
        log.push(`${method} ${path.replace(/^web\/lists\(guid'L'\)\/items\(7\)\//, '')}`);
        if (path.indexOf('associatedmembergroup') >= 0) return { Id: 5 };
        if (path.indexOf('getbytype(2)') >= 0) return { Id: 1073741826 };
        if (path.indexOf('addroleassignment') >= 0 && o.failAdd) throw new Error('denied');
        if (path.indexOf('getbyprincipalid') >= 0) return { RoleDefinitionBindings: { results: (o.bindings || [1073741827, 1073741826]).map((Id) => ({ Id })) } };
        if (path.indexOf('removeroleassignment') >= 0 && o.remove404) throw Object.assign(new Error('HTTP 404'), { status: 404 });
        return {};
      }
    };
    return { s: new ExamSender(g as unknown as Graph, {} as IAppConfig), log };
  };

  it('같은 이름 파일이 있어도 덮어쓰지 않고 새 이름으로 올린다(D-21)', async () => {
    const { s, log } = make();
    await s.uploadToChannel({ teamId: 't', channelId: 'c' } as never, '감독.xlsx', new ArrayBuffer(1));
    expect(log.some((l) => /upload .*감독\.xlsx rename$/.test(l))).toBe(true);
  });

  it('읽기 권한을 먼저 더한 뒤 편집 역할만 뺀다(D-22)', async () => {
    const { s, log } = make();
    await s.membersReadOnly(file);
    const steps = log.filter((l) => /roleassignment|breakrole/.test(l));
    expect(steps[0]).toMatch(/breakroleinheritance/);
    expect(steps[1]).toMatch(/addroleassignment\(principalid=5,roledefid=1073741826\)/);
    expect(steps[3]).toMatch(/removeroleassignment\(principalid=5,roledefid=1073741827\)/);
    expect(steps.some((l) => /removeroleassignment\(principalid=5,roledefid=1073741826\)/.test(l))).toBe(false);
  });

  it('읽기 권한을 더하지 못하면 편집 권한을 빼지 않는다(구성원이 파일을 못 여는 일 없음)', async () => {
    const { s, log } = make({ failAdd: true });
    await expect(s.membersReadOnly(file)).rejects.toThrow('denied');
    expect(log.some((l) => /removeroleassignment/.test(l))).toBe(false);
  });

  it('이미 없는 역할(404)은 넘어간다', async () => {
    const { s } = make({ remove404: true });
    await expect(s.membersReadOnly(file)).resolves.toBeUndefined();
  });
});
