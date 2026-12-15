import type { IAppConfig } from './config';

/** 테넌트 속성 설정에서 받는 글자 칸 */
const TEXT_KEYS: (keyof IAppConfig)[] = [
  'rootFolder',
  'rosterFilePath',
  'homeroomSheet',
  'studentSheet',
  'courseSheet',
  'enrollSheetPrefix',
  'scheduleFilePath',
  'feedbackName',
  'remindListName'
];
/** SharePoint 주소 칸(https://…sharepoint.com만) */
const URL_KEYS: (keyof IAppConfig)[] = ['siteUrl', 'rosterSiteUrl', 'settingsParentUrl', 'enrollFileUrl'];
/** 메일 칸 */
const MAIL_KEYS: (keyof IAppConfig)[] = ['teacherGroupMail', 'feedbackEmail'];
const MAX_TEXT = 400;

/** 줄바꿈·제어 글자 없는 짧은 글 */
const isText = (v: unknown): v is string => {
  if (typeof v !== 'string' || v.length > MAX_TEXT) return false;
  for (let i = 0; i < v.length; i++) if (v.charCodeAt(i) < 32) return false;
  return true;
};
const isSpUrl = (v: unknown): v is string => isText(v) && /^https:\/\/[a-z0-9-]+(?:-my)?\.sharepoint\.com(?:[/?#]|$)/i.test(v.trim());
const isMail = (v: unknown): v is string => isText(v) && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v.trim());

/**
 * 테넌트 속성(Storage Entity) JSON을 검사해 아는 칸·알맞은 모양만 남긴다(E-45).
 * 모르는 칸, 글자가 아닌 값, SharePoint가 아닌 주소, 메일 모양이 아닌 메일은 버린다(그 칸은 기본값을 쓴다)
 */
export function cleanTenantOverride(raw: unknown): Partial<IAppConfig> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {};
  const r = raw as Record<string, unknown>;
  const out: Partial<IAppConfig> = {};
  const put = (k: keyof IAppConfig, v: unknown): void => {
    (out as Record<string, unknown>)[k] = v;
  };
  TEXT_KEYS.forEach((k) => isText(r[k]) && put(k, r[k]));
  // 빈 글('')은 '비움'으로 그대로 받는다
  URL_KEYS.forEach((k) => (r[k] === '' || isSpUrl(r[k])) && put(k, String(r[k]).trim()));
  MAIL_KEYS.forEach((k) => (r[k] === '' || isMail(r[k])) && put(k, String(r[k]).trim()));
  const ccm = r.classChangeManagers;
  if (Array.isArray(ccm) && ccm.length <= 50 && ccm.every(isText)) put('classChangeManagers', ccm.slice());
  return out;
}
