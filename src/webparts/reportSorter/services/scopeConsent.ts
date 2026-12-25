import { WORK_PERM, workConsentText, workDeclinedText, workNoticeText, workStoppedText } from './teamsWorkPerm';
import { TEAM_CONSENT_NOTICE, TEAM_CONSENT_NOTICE_TEAMS, teamConsentText, teamDeclinedText, teamPopupBlockedText, teamStoppedText } from './teamMembers';

/**
 * 웹 버전(MSAL) 추가 권한 동의 창을 다루는 규칙(12회차 g2, R12C-1·R12F-3).
 * web/auth.ts의 MsalTokenProvider.getTokenFor가 이 함수들로 판단한다(시험이 같은 함수를 부르게 src에 둔다).
 *
 * 권한 묶음은 셋으로 나눈다.
 *  - 'teamMember': TeamMember.ReadWrite.All이 들어 있는 묶음(팀에 구성원 넣기). Team.ReadBasic.All이 함께 있어도 채널로 보지 않는다.
 *    이 권한은 관리자 동의가 있어야 해서 선생님 창에는 '동의' 단추 대신 '관리자 승인 필요'가 뜬다. 승인 필요 오류가 오면 곧바로
 *    관리자 동의 안내로 멈추고(앱을 다시 열기 전까지 창을 다시 띄우지 않음), 창을 닫은 것(user_cancelled)·거절은 실수일 수 있어
 *    처음 한 번은 멈추지 않는다: 같은 단추를 다시 누르면 창을 한 번 더 띄우고, 그때도 닫으면 멈춘다(13회차 g2, R13C-7).
 *  - 'channel': 채널 권한(ChannelMessage.Send·Team.ReadBasic.All·Channel.ReadBasic.All)이 하나라도 있는 묶음(예전 규칙 그대로).
 *  - 'work': EduAssignments.ReadBasic이 들어 있는 묶음(팀즈 과제에서 가져오기). 관리자 동의가 있어야 하고, 이 기능을 쓸 때만 받는다.
 *  - 'other': 그 밖(SharePoint 권한 등).
 * 묶음마다 멈춤·거절 수를 따로 세므로, 팀 넣기에서 창을 닫아도 채널 보내기는 막히지 않고 그 반대도 같다.
 */
export type ConsentGroup = 'channel' | 'teamMember' | 'work' | 'other';

const scopeName = (s: string): string => String(s || '').toLowerCase().split('/').pop() || '';

/** 이 권한 묶음이 어느 동의 묶음인지. channelScopes = 채널 권한 목록(web/auth CHANNEL_GRAPH_SCOPES) */
export function consentGroupOf(scopes: readonly string[], channelScopes: readonly string[]): ConsentGroup {
  const names = scopes.map(scopeName);
  if (names.indexOf('teammember.readwrite.all') >= 0) return 'teamMember';
  if (names.indexOf(WORK_PERM.toLowerCase()) >= 0) return 'work';
  const ch = channelScopes.map(scopeName);
  return names.some((n) => ch.indexOf(n) >= 0) ? 'channel' : 'other';
}

/** 팝업이 막혀(또는 빈 창으로) 창을 띄우지 못했는지 */
export function isPopupBlocked(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string };
  return /popup_window_error|empty_window_error|popup.*block/i.test(`${err.errorCode || ''} ${err.message || ''}`);
}

/** 권한 확인 창에서 '동의'를 누르지 않았는지(거절 AADSTS65004·access_denied, 창 닫기 user_cancelled) */
export function isDeclined(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /AADSTS65004|access_denied|user_cancelled|consent_declined/i.test(`${err.errorCode || ''} ${err.subError || ''} ${err.message || ''}`);
}

/**
 * 조용히 받기가 인터넷 연결 문제로 실패했는지(R13C-7). 이때는 동의 창을 띄우지 않고 연결을 확인하라고 한다
 * (동의가 없어서가 아니므로 창을 띄우면 '닫기'가 멈춤으로 쌓이고, 연결이 돌아와도 헷갈림)
 */
export function isNetworkError(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string };
  return /no_network_connectivity|endpoints_resolution_error|post_request_failed|get_request_failed|network_error|failed to fetch|networkerror/i.test(
    `${err.errorCode || ''} ${err.message || ''}`
  );
}

/** 조용히 받기가 연결 문제로 실패했을 때 글 */
export const CONSENT_NETWORK_TEXT = '인터넷 연결이 끊겨 권한을 확인하지 못했습니다. 연결을 확인한 뒤 같은 단추를 다시 눌러 주세요.';

/** 관리자 동의가 필요하거나 아직 동의하지 않은 권한 때문에 실패했는지 */
export function isConsentError(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /consent_required|AADSTS65001|AADSTS90094|AADSTS90008/i.test(`${err.errorCode || ''} ${err.subError || ''} ${err.message || ''}`);
}

/** 한 묶음의 안내 글과 멈춤 규칙 */
export interface IConsentRules {
  /** 승인 필요 오류가 왔을 때(멈춤) */
  admin: () => string;
  /** 거절·창 닫기가 declineStops번 쌓여 멈출 때 */
  stopped: () => string;
  /** 멈추기 전 거절·창 닫기 */
  declined: string;
  /** 창을 띄우기 직전 화면 위 안내 막대(없으면 띄우지 않음) */
  notice?: string;
  /** 몇 번 거절·창 닫기면 멈출지(채널·팀 넣기 2: 처음 닫은 뒤 다시 누르면 한 번 더 묻는다) */
  declineStops: number;
  /**
   * 창이 팝업 차단에 막혔을 때 이 묶음만의 글(없으면 부르는 쪽 popupBlockedText). 있으면 오류에 묶음과 종류 'blocked'를 붙여
   * 화면이 창 안 다시 단추를 둘 수 있게 한다(팀 넣기 창, R15U-1). 멈춤으로 세지 않는다
   */
  blocked?: string;
}

/**
 * 팀에 구성원 넣기 묶음 규칙: 승인 필요 오류는 곧바로 관리자 동의 안내(teamConsentText)로 멈춘다.
 * 창을 닫음·거절은 처음 한 번은 멈추지 않고(teamDeclinedText: 창 안 '권한 확인 다시'로 한 번 더, 승인 필요였다면 관리자에게),
 * 두 번째에 멈춘다(앱을 다시 열기 전까지 같은 창이 되풀이해 뜨지 않게, R13C-7). 두 번 닫아 멈춘 글(teamStoppedText)은
 * 승인 필요 글과 다르다(관리자가 이미 동의한 학교에서 창을 실수로 두 번 닫아도 '관리자 동의 필요'로 안내하지 않게, R14U-2).
 * inTeams: 창 앞 안내를 팀즈 판으로(브라우저 팝업 이야기 없이)
 */
export function teamMemberConsentRules(inTeams = false): IConsentRules {
  return {
    admin: teamConsentText,
    stopped: teamStoppedText,
    declined: teamDeclinedText(),
    notice: inTeams ? TEAM_CONSENT_NOTICE_TEAMS : TEAM_CONSENT_NOTICE,
    declineStops: 2,
    // 팝업 차단도 창 안 '권한 확인 다시'로(해요체, 브라우저·팀즈 판, R15U-1)
    blocked: teamPopupBlockedText(inTeams)
  };
}

/** 팀즈 과제에서 가져오기 묶음 규칙: 팀 넣기와 같다(승인 필요면 곧바로 멈춤, 창 닫기는 두 번째에 멈춤) */
export function workConsentRules(): IConsentRules {
  return { admin: workConsentText, stopped: workStoppedText, declined: workDeclinedText(), notice: workNoticeText(), declineStops: 2 };
}

/** 묶음별 멈춤 상태(앱을 연 동안). 앱을 다시 열면 새로 만든다 */
export class ConsentGate {
  private stops: { [g: string]: 'admin' | 'declined' | undefined } = {};
  private declines: { [g: string]: number } = {};

  public constructor(private rules: { channel: IConsentRules; teamMember: IConsentRules; work?: IConsentRules }) {}

  private rule(g: ConsentGroup): IConsentRules | undefined {
    return g === 'channel' ? this.rules.channel : g === 'teamMember' ? this.rules.teamMember : g === 'work' ? this.rules.work || workConsentRules() : undefined;
  }

  /** 이 묶음을 멈춘 까닭('admin'·'declined'). 시험·진단용 */
  public stopOf(g: ConsentGroup): 'admin' | 'declined' | undefined {
    return this.stops[g];
  }

  /** 이미 멈춘 묶음이면 그 글(창을 다시 띄우지 않는다), 아니면 undefined */
  public stoppedText(g: ConsentGroup): string | undefined {
    const r = this.rule(g);
    const s = this.stops[g];
    if (!r || !s) return undefined;
    return s === 'admin' ? r.admin() : r.stopped();
  }

  /** 창을 띄우기 직전 안내 */
  public notice(g: ConsentGroup): string | undefined {
    const r = this.rule(g);
    return r ? r.notice : undefined;
  }

  /** 이 묶음만의 팝업 차단 글(없으면 undefined: 부르는 쪽 기본 글, R15U-1) */
  public blockedText(g: ConsentGroup): string | undefined {
    const r = this.rule(g);
    return r ? r.blocked : undefined;
  }

  /**
   * 창이 실패했을 때 화면에 보일 글(이 묶음 규칙에 해당하지 않으면 undefined: 부르는 쪽 기본 처리).
   * 팝업 차단은 여기서 다루지 않는다(멈추지 않고 '같은 단추를 다시').
   */
  public failed(g: ConsentGroup, err: unknown): string | undefined {
    const r = this.rule(g);
    if (!r) return undefined;
    if (isConsentError(err)) {
      this.stops[g] = 'admin';
      return r.admin();
    }
    if (isDeclined(err)) {
      this.declines[g] = (this.declines[g] || 0) + 1;
      if (this.declines[g] >= r.declineStops) {
        this.stops[g] = r.declineStops <= 1 ? 'admin' : 'declined';
        return r.declineStops <= 1 ? r.admin() : r.stopped();
      }
      return r.declined;
    }
    return undefined;
  }
}

/** getTokenWithConsent가 쓰는 것들(MSAL을 직접 쓰지 않게 함수로 받는다) */
export interface IConsentDeps {
  gate: ConsentGate;
  channelScopes: readonly string[];
  /** 조용히 받기(실패하면 던짐) */
  silent: () => Promise<string>;
  /** 동의 창 */
  popup: () => Promise<string>;
  /** 화면 위 안내 막대(text 없으면 닫기) */
  notify: (text: string | undefined) => void;
  /** 팝업 차단 글 */
  popupBlockedText: string;
  /** 채널·팀이 아닌 권한 창을 닫았을 때 글 */
  scopeDeclinedText: string;
  /** 그 밖의 MSAL 오류를 한국어 오류로 */
  authError: (e: unknown) => Error;
}

/**
 * 동의 오류의 종류(화면이 단추를 고르게, R14U-5): admin = 승인 필요로 멈춤, stopped = 두 번 닫아 멈춤,
 * declined = 처음 닫음(멈추지 않음, 다시 띄울 수 있음), network = 연결이 끊겨 확인하지 못함,
 * blocked = 창이 팝업 차단에 막힘(멈추지 않음, 팝업을 허용한 뒤 다시, R15U-1)
 */
export type ConsentKind = 'admin' | 'stopped' | 'declined' | 'network' | 'blocked';

/** 화면에 그대로 보이는 오류(plain). consentGroup으로 어느 기능의 권한 문제인지, consentKind로 어떤 멈춤인지 알린다 */
export function consentError(text: string, x: unknown, group: ConsentGroup, kind?: ConsentKind): Error {
  // 상태 번호는 붙이지 않는다(403이면 화면이 '팀 구성원인지 확인'처럼 엉뚱하게 안내함)
  return Object.assign(new Error(text), {
    plain: true,
    errorCode: x ? (x as { errorCode?: string }).errorCode : undefined,
    ...(group !== 'other' ? { consentGroup: group } : {}),
    ...(kind ? { consentKind: kind } : {}),
    ...(kind === 'network' ? { consentNetwork: true } : {})
  });
}

/** 이 묶음의 지금 멈춤 상태로 본 오류 종류(멈췄으면 admin·stopped, 아니면 declined) */
function kindOf(gate: ConsentGate, group: ConsentGroup): ConsentKind {
  const s = gate.stopOf(group);
  return s === 'admin' ? 'admin' : s ? 'stopped' : 'declined';
}

/**
 * 추가 권한 토큰: 조용히 시도하고 안 되면 동의 창. 멈춘 묶음이면 창 없이 그 글로 멈춘다(되풀이 막기, R4F-8·R5U-1·R12F-3).
 * scopes = 받을 권한, deps = MSAL 쪽 함수들
 */
export async function getTokenWithConsent(scopes: readonly string[], deps: IConsentDeps): Promise<string> {
  try {
    return await deps.silent();
  } catch (e) {
    // 연결 문제는 동의 창으로 가지 않는다(R13C-7): 멈춤으로 세지 않고 다시 누르면 다시 시도
    if (isNetworkError(e)) throw consentError(CONSENT_NETWORK_TEXT, e, 'other', 'network');
    const group = consentGroupOf(scopes, deps.channelScopes);
    const stopped = deps.gate.stoppedText(group);
    if (stopped) throw consentError(stopped, undefined, group, kindOf(deps.gate, group));
    // 채널·팀 권한을 처음 받는 때: 무슨 창인지 화면 위에 미리 알린다(R3U-3)
    const note = deps.gate.notice(group);
    if (note) deps.notify(note);
    try {
      const t = await deps.popup();
      if (note) deps.notify(undefined);
      return t;
    } catch (x) {
      // 거절·창 닫기: 로그인은 그대로 두고 이 기능만 멈춘다(안내 막대는 닫음, 오류 글이 까닭을 알림)
      if (note) deps.notify(undefined);
      // 팝업 차단: 로그인이 끊긴 것이 아니라 [다시 로그인] 단추가 없으니 '같은 단추를 다시'로(R4U-2).
      // 묶음만의 글이 있으면(팀 넣기) 묶음·종류를 붙여 창 안 '권한 확인 다시'로(R15U-1). 멈춤으로 세지 않는다
      if (isPopupBlocked(x)) {
        const own = deps.gate.blockedText(group);
        throw own ? consentError(own, x, group, 'blocked') : consentError(deps.popupBlockedText, x, 'other');
      }
      const text = deps.gate.failed(group, x);
      if (text) throw consentError(text, x, group, kindOf(deps.gate, group));
      // 채널·팀이 아닌 추가 권한 창을 닫거나 '동의'를 누르지 않음(R5U-6)
      if (isDeclined(x) && !isConsentError(x)) throw consentError(deps.scopeDeclinedText, x, 'other');
      throw deps.authError(x);
    }
  }
}
