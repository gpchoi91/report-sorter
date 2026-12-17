/** OpenAPI 3 설명서(작업 목록에서 만든다). 피클 같은 AI 비서가 읽고 부를 수 있게 */
import { IParam, publicOps } from './ops';

export function schemaOf(p: IParam): Record<string, unknown> {
  if (p.type === 'array' && p.items === 'file')
    return {
      type: 'array',
      items: { type: 'object', required: ['name', 'base64'], properties: { name: { type: 'string', description: '파일 이름(폴더 경로 포함 가능)' }, base64: { type: 'string', description: '파일 내용(base64)' } } },
      description: p.desc
    };
  if (p.type === 'array') return { type: 'array', items: { type: p.items || 'string' }, description: p.desc };
  return { type: p.type, description: p.desc };
}

export function openApi(base: string, version: string): Record<string, unknown> {
  const paths: Record<string, unknown> = {
    '/v1/ops': {
      get: {
        operationId: 'listOps',
        summary: '이 키로 쓸 수 있는 작업 목록(작업 이름·설명·받는 값)',
        responses: { '200': { description: '{ ok, result: [{ name, summary, write, params }] }' } }
      }
    },
    '/v1/key': {
      get: { operationId: 'keyInfo', summary: '이 키 정보(종류·만든 사람)', responses: { '200': { description: 'ok' } } },
      delete: { operationId: 'revokeThisKey', summary: '이 키 지우기(바로 못 쓰게 됨)', responses: { '200': { description: 'ok' } } }
    }
  };
  // 키 없이 보이는 형식이라 선생님용 키로 열리는 읽기 작업만(2026-12-17)
  for (const op of publicOps()) {
    const props: Record<string, unknown> = {};
    const required: string[] = [];
    Object.keys(op.params || {}).forEach((k) => {
      const p = (op.params || {})[k];
      props[k] = schemaOf(p);
      if (p.required) required.push(k);
    });
    const who = op.level === 'teacher' ? '' : ' [관리자용 키 + 앱 관리자만]';
    paths[`/v1/ops/${op.name}`] = {
      post: {
        operationId: op.name.replace(/-([a-z])/g, (_m, c: string) => c.toUpperCase()),
        summary: `${op.summary}${who}`,
        description: op.write ? '무언가를 바꾸거나 보냅니다(내 이름으로). 사용자가 원한 것인지 확인한 뒤 부르세요.' : '읽기만 합니다.',
        requestBody: { required: required.length > 0, content: { 'application/json': { schema: { type: 'object', properties: props, required: required.length ? required : undefined } } } },
        responses: {
          '200': { description: '{ ok: true, result }' },
          '400': { description: '받는 값이 틀림 { ok: false, error }' },
          '401': { description: '키가 없거나 틀림, 또는 Microsoft 로그인이 만료됨(키를 다시 만들어야 함)' },
          '403': { description: '이 키·이 선생님에게 열리지 않은 작업' },
          '404': { description: '없는 작업 또는 찾는 대상이 없음' },
          '409': { description: '이름이 겹치는 등 다시 골라야 함(error에 후보)' }
        }
      }
    };
  }
  return {
    openapi: '3.0.3',
    info: {
      title: '대진고 편의 기능 API',
      version,
      description: '대진고 편의 기능(Teams 앱)의 기능을 부르는 API. 모든 요청에 Authorization: Bearer <접속 키>. 키를 만든 선생님 본인으로 움직입니다.'
    },
    servers: [{ url: base }],
    security: [{ bearer: [] }],
    components: { securitySchemes: { bearer: { type: 'http', scheme: 'bearer' } } },
    paths
  };
}
