/**
 * 저장된 자료(회람·채팅·연수·설정 JSON 등)에서 온 주소를 링크(href)로 그릴 때 쓰는 공용 검사(M-4).
 * 설정 폴더의 JSON은 모든 선생님이 고칠 수 있어 'javascript:' 같은 주소가 들어갈 수 있다.
 * React 16은 그런 주소를 막지 않으므로, 링크로 그리기 전에 반드시 이 함수를 거친다.
 *  - 허용: http://, https:// 로 시작하는 주소, '/'로 시작하는 사이트 안 상대 경로(SharePoint)
 *  - mailto: 는 따로 허용할 때만(채팅 본문 HTML)
 *  - 나머지(javascript:, data:, vbscript:, //다른곳, 상대 경로 등)는 undefined → 링크 대신 글자로 보인다
 */
export function safeUrl(u: unknown, opts?: { mailto?: boolean }): string | undefined {
  if (typeof u !== 'string') return undefined;
  const s = u.trim();
  if (!s) return undefined;
  // 브라우저는 주소 안의 탭·줄바꿈과 앞쪽 제어 문자를 지우고 읽는다('java\tscript:' 같은 우회를 막는다)
  // eslint-disable-next-line no-control-regex
  const compact = s.replace(/[\u0000- \u007f-\u009f]/g, '');
  if (/^https?:\/\//i.test(compact)) return s;
  if (opts && opts.mailto && /^mailto:/i.test(compact)) return s;
  // 사이트 안 상대 경로: '/'로 시작하되 '//'(다른 사이트)나 '/\'는 아님
  if (/^\/(?![/\\])/.test(compact)) return s;
  return undefined;
}
