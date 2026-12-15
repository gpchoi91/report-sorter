import { SPHttpClient } from '@microsoft/sp-http';
import { IAppConfig } from './config';
import { cleanTenantOverride } from './spOverrideClean';

export const STORAGE_ENTITY_KEY = 'ReportSorterConfig';

/**
 * 관리자가 테넌트 속성(Storage Entity)에 JSON 설정을 넣어 두면 그 값이 우선한다.
 * 내년에 사이트·폴더가 바뀌어도 앱을 다시 빌드하지 않고 바꿀 수 있다.
 * 테넌트 속성은 앱 밖에서 바뀔 수 있어, 아는 칸·알맞은 모양만 받는다(E-45, cleanTenantOverride).
 */
export async function loadTenantOverride(spHttp: SPHttpClient, webAbsoluteUrl: string): Promise<Partial<IAppConfig>> {
  try {
    const res = await spHttp.get(
      `${webAbsoluteUrl}/_api/web/GetStorageEntity('${STORAGE_ENTITY_KEY}')`,
      SPHttpClient.configurations.v1
    );
    if (!res.ok) return {};
    const j = await res.json();
    return j && j.Value ? cleanTenantOverride(JSON.parse(j.Value)) : {};
  } catch {
    return {};
  }
}
