/**
 * Claude 같은 AI가 '사용자 지정 커넥터'로 붙는 MCP 통로(Streamable HTTP, JSON 응답만).
 * 작업(OPS)을 그대로 도구로 보여 주고, 부르면 접속 키와 같은 규칙(그 선생님 본인 권한, 키 종류별 허용 목록)으로 돈다.
 * 인증은 OAuth(server.ts): 학교 Microsoft 로그인 → 선생님용(관리자는 고르면 관리자용) 키를 액세스 토큰으로 준다.
 */
import { IParam } from './ops';
import { schemaOf } from './openapi';
import { publicError } from './context';

export const MCP_PROTOCOLS = ['2025-06-18', '2025-03-26', '2024-11-05'];
export const WRITE_NOTE = '\n[바꾸거나 보내는 작업(내 이름으로 남음): 부르기 전에 무엇을 할지 사용자에게 보여 주고 확인을 받으세요]';

export const MCP_INSTRUCTIONS = [
  '대진고 편의 기능(Teams 앱)을 로그인한 선생님 본인으로 씁니다.',
  '날짜는 YYYY-MM-DD(한국 시각), 요일 번호는 0=월 … 4=금.',
  '지금은 읽기 도구만 있습니다. 채팅 보내기·특별실 예약·투표·보고서 올리기 같은 일은 이 연결로 할 수 없으니 앱 화면에서 하도록 안내하세요.',
  '학생은 학년·반·번호(학번)로만 나옵니다. 학생 이름·계정은 이 연결로 주지 않습니다.',
  '409 오류는 이름이 겹친다는 뜻이고 오류에 후보가 있습니다. 사용자에게 누구인지 물은 뒤 이메일로 다시 부르세요.',
  '401에 로그인 만료나 학년도 끝이 나오면 커넥터를 다시 연결해야 합니다(연결은 만든 학년도 끝, 2월 마지막 날까지).'
].join('\n');

export interface IOpInfo {
  name: string;
  summary: string;
  write: boolean;
  params: { [k: string]: IParam };
}

export interface IRpcError {
  code: number;
  message: string;
}

/** 작업 목록 → MCP 도구 목록 */
export function toolsOf(ops: IOpInfo[]): Record<string, unknown>[] {
  return ops.map((o) => {
    const props: Record<string, unknown> = {};
    const required: string[] = [];
    Object.keys(o.params || {}).forEach((k) => {
      const p = o.params[k];
      props[k] = schemaOf(p);
      if (p.required) required.push(k);
    });
    return {
      name: o.name,
      description: `${o.summary}${o.write ? WRITE_NOTE : ''}`,
      inputSchema: { type: 'object', properties: props, ...(required.length ? { required } : {}) },
      annotations: { readOnlyHint: !o.write, destructiveHint: !!o.write, openWorldHint: false }
    };
  });
}

export interface IMcpDeps {
  serverName: string;
  version: string;
  /** 이 키로 쓸 수 있는 작업 */
  listOps(): Promise<IOpInfo[]>;
  /** 있는 작업 이름인지(권한은 runOp가 본다) */
  exists(name: string): boolean;
  /** 작업 실행(권한 확인 포함). 실패는 status가 있는 오류 */
  runOp(name: string, args: Record<string, unknown>): Promise<unknown>;
}

const err = (id: unknown, code: number, message: string): Record<string, unknown> => ({ jsonrpc: '2.0', id: id === undefined ? null : id, error: { code, message } });
const ok = (id: unknown, result: unknown): Record<string, unknown> => ({ jsonrpc: '2.0', id, result });

/** JSON-RPC 메시지 하나. 알림(id 없음)이면 undefined */
export async function handleRpc(msg: unknown, d: IMcpDeps): Promise<Record<string, unknown> | undefined> {
  if (!msg || typeof msg !== 'object' || Array.isArray(msg)) return err(null, -32600, '잘못된 요청입니다.');
  const m = msg as { jsonrpc?: string; id?: unknown; method?: unknown; params?: unknown };
  const isNote = !('id' in m);
  if (m.jsonrpc !== '2.0' || typeof m.method !== 'string') return isNote ? undefined : err(m.id, -32600, '잘못된 요청입니다.');
  if (isNote) return undefined; // notifications/initialized 등
  const params = (m.params && typeof m.params === 'object' ? m.params : {}) as Record<string, unknown>;
  switch (m.method) {
    case 'initialize': {
      const want = String(params.protocolVersion || '');
      return ok(m.id, {
        protocolVersion: MCP_PROTOCOLS.indexOf(want) >= 0 ? want : MCP_PROTOCOLS[0],
        capabilities: { tools: { listChanged: false } },
        serverInfo: { name: d.serverName, version: d.version },
        instructions: MCP_INSTRUCTIONS
      });
    }
    case 'ping':
      return ok(m.id, {});
    case 'tools/list':
      return ok(m.id, { tools: toolsOf(await d.listOps()) });
    case 'tools/call': {
      const name = String(params.name || '');
      const args = params.arguments && typeof params.arguments === 'object' && !Array.isArray(params.arguments) ? (params.arguments as Record<string, unknown>) : {};
      if (!d.exists(name)) return err(m.id, -32602, `'${name}' 도구는 없습니다.`);
      try {
        const result = await d.runOp(name, args);
        return ok(m.id, { content: [{ type: 'text', text: JSON.stringify(result === undefined ? null : result, null, 1) }] });
      } catch (e) {
        const status = (e as { status?: number }).status;
        const msg = publicError(e);
        if (msg !== (e as Error).message) console.error(`[rs-api] 도구 ${name}:`, (e as Error).message);
        const text = `${status ? `${status} ` : ''}${msg}`;
        return ok(m.id, { content: [{ type: 'text', text }], isError: true });
      }
    }
    case 'resources/list':
      return ok(m.id, { resources: [] });
    case 'prompts/list':
      return ok(m.id, { prompts: [] });
    default:
      return err(m.id, -32601, `지원하지 않는 메서드: ${m.method}`);
  }
}
