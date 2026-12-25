/**
 * 시험용 가짜 Graph가 함께 쓰는 규칙: 실제 서버(SharePoint)가 받지 않는 요청은 가짜 서버도 400으로 돌려준다.
 * (2026-12-25: 가짜 서버가 잘못된 목록 요청을 그냥 받아 주어, 사진을 처음 올린 뒤에야 오류 400이 드러났다)
 */
import { GraphError } from './graph';

/** SharePoint가 받지 않는 요청 꼴이면 까닭, 괜찮으면 undefined */
export function badGraphUrl(url: string): string | undefined {
  const u = decodeURIComponent(url);
  // 파일 목록에 미리 보기를 펼치는 꼴은 OneDrive for Business·SharePoint에서 되지 않는다
  if (/\/children\?.*\$?expand=/i.test(u)) return '파일 목록(children)에 expand';
  // OData: 괄호 안 옵션은 모두 $로 시작한다. $expand=fields($select=…)
  if (/[?&]\$?expand=[^&]*\((?!\$)/i.test(u)) return 'expand 괄호 안 옵션에 $가 없음';
  if (/[?&](?:select|top|expand|filter|orderby)=/i.test(u)) return '옵션 이름에 $가 없음';
  return undefined;
}

/** 가짜 Graph의 call 맨 앞에서 부른다 */
export function checkGraphUrl(url: string): void {
  const why = badGraphUrl(url);
  if (why) throw new GraphError(400, `잘못된 요청: ${why}`, 'invalidRequest');
}

/** 폴더 목록을 실제처럼 200개씩 나눠 준다(다음 쪽 주소는 https로 시작하는 전체 주소) */
export function childPage<T>(url: string, all: T[]): { value: T[]; '@odata.nextLink'?: string } {
  checkGraphUrl(url);
  const at = Number((/[?&]\$skiptoken=(\d+)/.exec(url) || [])[1] || 0);
  const base = url.replace(/^https:\/\/[^/]+\/v1\.0/, '').replace(/&\$skiptoken=\d+/, '');
  const next = at + 200;
  return { value: all.slice(at, next), ...(next < all.length ? { '@odata.nextLink': `https://graph.microsoft.com/v1.0${base}&$skiptoken=${next}` } : {}) };
}
