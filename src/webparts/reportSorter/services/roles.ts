import { IAppConfig, IAppData, IAppSettings, IPerson, adminList, classChangeManagers, enrollManagers, m365Managers, roleLabel, caManagers, notYetLive, ttManagers } from './config';
import { DUTY_KINDS, dutyManagers } from './duty';
import { deptList, deptManagers, withManagers } from './training';
import { deptSpaces } from './deptSpace';
import { wpDepts, wpSettings, withWp, withWpDept } from './weeklyPlan';
import { IRoles, cleanPeople, getAt, pickRoles, roleDiff, rolePaths } from './adminRecord';

export interface IRoleRow {
  /** 설정 키(settings.changes의 열쇠와 같음) */
  key: string;
  role: string;
  desc: string;
  list: IPerson[];
  apply: (s: IAppSettings, l: IPerson[]) => IAppSettings;
}

/**
 * 역할별 담당자 목록(관리 › 담당자·권한과 새 학년도 체크리스트·인수인계 문서가 같이 씀).
 * 담당자가 있는 기능을 새로 만들면 여기에 더한다 → 체크리스트·인수인계 문서에도 저절로 들어간다.
 */
export function roleRows(config: IAppConfig, data: Pick<IAppData, 'settings'>): IRoleRow[] {
  return [
    {
      key: 'admins',
      role: '관리자',
      desc: '이 관리 화면을 쓰고, 📮 오류·개선 요청을 받습니다. 모든 기능을 언제나 쓸 수 있습니다.',
      list: adminList(config, data.settings),
      apply: (s, l) => ({ ...s, admins: l })
    },
    {
      key: 'classChangeManagers',
      role: '수업 변경·시험 감독 안내 담당자',
      desc: '수업 변경·시험 감독 안내 타일이 보이는 선생님입니다(수업 변경 안내·시험 감독 알림 두 탭). 담당자도 기능 화면에서 스스로 인수인계할 수 있습니다.',
      list: classChangeManagers(config, data.settings),
      apply: (s, l) => ({ ...s, classChangeManagers: l })
    },
    {
      key: 'enrollment.managers',
      role: '학적변동 입력 담당자',
      desc: '학적변동 입력 탭이 보이고 엑셀에 기록·채널 알림을 할 수 있는 선생님입니다.',
      list: enrollManagers(data.settings),
      apply: (s, l) => ({ ...s, enrollment: { ...(s.enrollment || {}), managers: l } })
    },
    ...DUTY_KINDS.map((k) => ({
      key: `duty.managers.${k.key}`,
      role: `${k.name} 담당자`,
      desc: `지도 당번에서 ${k.name} 당번을 정하고, 변경 요청을 수락·거절하고, 당번 안내를 보냅니다.`,
      list: dutyManagers(data.settings, k.key),
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => ({
        ...s,
        duty: { ...(s.duty || {}), managers: { ...((s.duty && s.duty.managers) || {}), [k.key]: l } }
      })
    })),
    {
      key: 'm365.managers',
      role: 'M365 간편 관리센터 담당자',
      desc: '🧰 M365 간편 관리센터 타일이 보이는 선생님입니다(관리자는 늘 씀). 계정 그룹·라이선스·비밀번호·연락처를 바꾸고 계정·그룹을 만듭니다. 실제로 바꾸려면 그 계정에 Microsoft 365 사용자 관리자 등 역할도 있어야 합니다.',
      list: m365Managers(data.settings),
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => ({ ...s, m365: { ...(s.m365 || {}), managers: l } })
    },
    {
      key: 'ttMake.managers',
      role: '시간표 짜기 담당자',
      desc: '🧩 시간표 짜기 타일이 보이는 선생님입니다(관리자는 늘 씀). 한 분도, 두세 분도 넣을 수 있습니다. 한 부서 모두에게 열려면 부서 공간 › 부서 관리의 자주 쓰는 기능에서 체크합니다. 초안은 저마다 자기 원드라이브에 저장되어 서로 보이지 않습니다.',
      list: ttManagers(data.settings),
      // '관리자만'으로 저장돼 있으면 담당자를 넣어도 안 보이므로 함께 연다
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => {
        const f = s.features && s.features.ttMake;
        return { ...s, ttMake: { ...(s.ttMake || {}), managers: l }, ...(l.length && f && f.mode !== 'managers' ? { features: { ...s.features, ttMake: { ...f, mode: 'managers' as const } } } : {}) };
      }
    },
    ...(notYetLive('classAssign')
      ? []
      : [
          {
            key: 'classAssign.managers',
            role: '반 배정 담당자',
            desc: '🏫 반 배정 타일이 보이는 선생님입니다(관리자는 늘 씀). 학생 성적과 떼어 놓을 학생을 다루므로 꼭 필요한 분만 넣습니다. 부서 공간의 자주 쓰는 기능에 넣어도 담당자가 아니면 열리지 않습니다. 넣은 자료는 저마다 자기 원드라이브에 저장되어 서로 보이지 않습니다.',
            list: caManagers(data.settings),
            // '관리자만'으로 저장돼 있으면 담당자를 넣어도 안 보이므로 함께 연다
            apply: (s: IAppSettings, l: IPerson[]): IAppSettings => {
              const f = s.features && s.features.classAssign;
              return { ...s, classAssign: { ...(s.classAssign || {}), managers: l }, ...(l.length && f && f.mode !== 'managers' ? { features: { ...s.features, classAssign: { ...f, mode: 'managers' as const } } } : {}) };
            }
          }
        ]),
    // 연수증 제출: 부서별 연수 담당자(부서는 연수증 제출 › 부서·담당자에서 만듦)
    ...deptList(data.settings, true).map((d) => ({
      key: `training.managers.${d.id}`,
      role: `${d.name} 연수 담당자${d.hidden ? ' (숨긴 부서)' : ''}`,
      desc: `연수증 제출에서 ${d.name} 연수를 등록하고, 제출 현황을 보고, 안 낸 분께 독촉합니다.`,
      list: deptManagers(data.settings, d.id),
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => withManagers(s, d.id, l)
    })),
    // 부서 공간(2.1.0): 켠 부서의 부서 관리자(부서 인원은 관리 › 부서 공간)
    ...deptSpaces(data.settings)
      .filter((d) => d.on)
      .map((d) => ({
        key: `deptSpaces.${d.id}`,
        role: `${d.name} 부서 관리자`,
        desc: `${d.name} 부서 공간 안 ⚙️ 부서 관리에서 부서 공지·업무 분장·보일 기능을 정합니다. 부서 인원은 관리 › 부서 공간에서 바꿉니다.`,
        list: d.managers,
        apply: (s: IAppSettings, l: IPerson[]): IAppSettings => ({
          ...s,
          deptSpaces: { ...(s.deptSpaces || {}), [d.id]: { ...((s.deptSpaces && s.deptSpaces[d.id]) || {}), managers: l } }
        })
      })),
    // 주간 업무 계획(N-43): 부서별 작성 담당자와 올리는 선생님
    ...wpDepts(data.settings).map((d) => ({
      key: `weeklyPlan.depts.${d.id}.writers`,
      role: `${d.name} 주간 계획 작성 담당자${d.off ? ' (끈 부서)' : ''}`,
      desc: `주간 업무 계획에서 ${d.name} 칸을 씁니다(그 부서 부서 관리자도 언제나 씀). 부서 관리자가 주간 계획 화면에서 정할 수도 있습니다.`,
      list: d.writers,
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => withWpDept(s, d.id, { writers: l })
    })),
    {
      key: 'weeklyPlan.posters',
      role: '주간 계획 올리는 선생님',
      desc: '모은 주간 업무 계획을 채널에 올립니다. 비워 두면 관리자와 교무 부서의 부장·담당자가 올립니다.',
      list: wpSettings(data.settings).posters || [],
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => withWp(s, { posters: l })
    }
  ];
}

/** 권한 명단 칸 경로의 이름(부서·지도 이름까지, 관리 화면의 옮기기·차이 안내에서 씀) */
export function roleName(path: string[], settings: IAppSettings): string {
  const [a, b, c] = path;
  if (a === 'duty') {
    const k = DUTY_KINDS.filter((x) => x.key === c)[0];
    return `${k ? k.name : c} 담당자`;
  }
  if (a === 'training') {
    const d = deptList(settings, true).filter((x) => x.id === c)[0];
    return `${d ? d.name : c} 연수 담당자`;
  }
  if (a === 'deptSpaces') {
    const d = deptSpaces(settings).filter((x) => x.id === b)[0];
    return `${d ? d.name : b} 부서 관리자`;
  }
  if (a === 'weeklyPlan' && b === 'depts') {
    const d = deptSpaces(settings).filter((x) => x.id === c)[0];
    return `${d ? d.name : c} 주간 계획 작성 담당자`;
  }
  return roleLabel(path);
}

const pKey = (p: IPerson): string => ((p && p.email) || '').trim().toLowerCase() || `name:${((p && p.name) || '').trim()}`;

/**
 * 명단을 a에서 b로 바꾸면 새로 권한을 얻는 분·권한이 빠지는 분(확인 창에 이름으로 적기, R2U-1).
 * 한 줄 = '이름(역할)'. 같은 분이 여러 칸이면 칸마다 한 줄.
 */
export function roleGainLose(a: IRoles, b: IRoles, settings: IAppSettings): { gain: string[]; lose: string[] } {
  const gain: string[] = [];
  const lose: string[] = [];
  roleDiff(a, b).forEach((d) => {
    const name = roleName(d.path, settings);
    const ak = d.a.map(pKey);
    const bk = d.b.map(pKey);
    d.b.filter((p) => ak.indexOf(pKey(p)) < 0).forEach((p) => gain.push(`${p.name}(${name})`));
    d.a.filter((p) => bk.indexOf(pKey(p)) < 0).forEach((p) => lose.push(`${p.name}(${name})`));
  });
  return { gain, lose };
}

/** '설정 파일 명단 반영' 확인 창 글(R2U-1) */
export function adoptConfirmText(a: IRoles, b: IRoles, settings: IAppSettings): string {
  const { gain, lose } = roleGainLose(a, b, settings);
  const lines = ['설정 파일 명단으로 바꾸면 다음과 같이 됩니다.'];
  lines.push(gain.length ? `• 새로 권한을 얻는 분: ${gain.join(', ')}` : '• 새로 권한을 얻는 분: 없음');
  lines.push(lose.length ? `• 권한이 빠지는 분: ${lose.join(', ')}` : '• 권한이 빠지는 분: 없음');
  lines.push('설정 파일은 모든 선생님이 고칠 수 있으니, 모르는 이름이 있으면 바꾸지 마세요.');
  return lines.join('\n');
}

/**
 * 옮기기 확인 화면에서 '확인 필요'로 표시할 이름(R2F-8): 확인된 명단(기본 관리자가 저장한 설정 파일 판·이 기기의 마지막 명단)
 * 어디에도 그 칸에 없던 분. 돌려주는 값 = '칸 경로(점으로 이음)|사람 열쇠'. 확인된 명단이 하나도 없으면 모든 이름.
 */
export function unconfirmedPeople(target: IRoles, confirmed: IRoles[]): string[] {
  const out: string[] = [];
  rolePaths(target).forEach((path) => {
    const ok: string[] = [];
    confirmed.forEach((c) => (cleanPeople(getAt(c, path)) || []).forEach((p) => ok.push(pKey(p))));
    (cleanPeople(getAt(target, path)) || []).forEach((p) => {
      if (ok.indexOf(pKey(p)) < 0) out.push(`${path.join('.')}|${pKey(p)}`);
    });
  });
  return out;
}
export const unconfirmedKey = (path: string[], p: IPerson): string => `${path.join('.')}|${pKey(p)}`;

/**
 * 담당자·관리자 바꾸기 창의 경고(ManagerPicker). 저장하면 자기가 빠지는 경우, 이메일 없는 관리자 항목.
 * admin = 지금 관리자인지, adminAfter = 저장한 뒤에도 관리자인지(관리자 명단일 때만 의미), meIn = 지금·저장 뒤 명단에 내가 있는지.
 */
export function pickerWarning(o: { adminRole: boolean; admin: boolean; adminAfter: boolean; meBefore: boolean; meAfter: boolean; noMail: string[] }): string | undefined {
  const lose = o.adminRole ? o.admin && !o.adminAfter : o.meBefore && !o.meAfter && !o.admin;
  const self = lose ? `선생님 자신이 빠져 있어 저장하면 더는 ${o.adminRole ? '관리 화면을' : '이 기능을'} 쓸 수 없습니다.` : '';
  // 이메일 없이 이름만 있는 관리자 항목은 적용되지 않는다(동명이인 권한 상승 막기)
  const noMail = o.adminRole && o.noMail.length ? `${o.noMail.join(', ')} 선생님은 이메일이 없어 관리자로 적용되지 않습니다. 목록에서 다시 골라 주세요.` : '';
  return [self, noMail].filter(Boolean).join(' ') || undefined;
}

// ---------------------------------------------------------------- 담당자·권한 화면 글(4회차: 시험할 수 있게 여기 둠)

/** 다음 기본 관리자 정하기 확인 글(R3U-10: 이름 받침과 상관없게, '이분') */
export function successorAskText(p: IPerson): string {
  return `다음 기본 관리자: ${p.name}(${p.email || '이메일 없음'})\n이분으로 정할까요? 관리자 명단에도 함께 들어갑니다.`;
}

/**
 * 인수인계 요청을 남긴 분 표시(R3C-7·R3F-4·R4F-4·R4U-12). 설정 파일에 적힌 이름은 누구나 쓸 수 있어 버전 기록의 '고친 사람'과 견준 결과를 함께 보인다.
 * 그 기록도 편집 권한이 있는 분은 꾸밀 수 있어 '확인함'처럼 단정하지 않는다(note = 이름 아래 흐린 글로 늘 보이는 주의, R5F-5).
 * author 없음: checked = false면 아직 확인하지 않음, true면 확인 중. ready = 반영 단추를 켜도 되는지(확인이 끝남)
 */
export function requestWhoText(
  r: { by: string; byMail: string },
  author?: { state: 'ok' | 'other' | 'unknown'; by?: string; changed?: boolean },
  checking: boolean = true
): { text: string; warn: boolean; note?: string; ready: boolean } {
  const named = r.by || r.byMail || '알 수 없음';
  if (!author) return { text: checking ? `${named}(확인 중…)` : `${named}(아직 확인하지 않음)`, warn: false, ready: false };
  // 반영 직전 다시 확인에서 내용이 바뀐 것을 알았음(R6U-2): 반영하지 않고 다시 열어 확인
  if (author.changed) return { text: `${named} ⚠ 화면을 연 뒤 바뀐 요청입니다. 앱을 다시 열어 바뀐 내용과 요청한 분을 확인해 주세요.`, warn: true, ready: false };
  if (author.state === 'ok')
    return {
      text: `${named} (고친 사람 기록으로도 이분)`,
      // 터치 기기에서도 보이게 본문 한 줄로(R5F-5: 마우스를 올려야 보이는 title에만 두지 않음)
      note: "설정 파일 버전 기록의 '고친 사람'으로 본 것이라 틀릴 수 있습니다. 반영 전에 요청한 분께 한 번 확인해 주세요.",
      warn: false,
      ready: true
    };
  if (author.state === 'other')
    return {
      text: `${named} ⚠ 고친 사람 기록으로는 다른 분(${author.by || '알 수 없음'})이 마지막으로 바꾼 요청입니다. 반영하지 마세요.`,
      note: "요청한 분께 직접 확인하고, 모르는 요청이면 '반영하지 않고 지우기'를 눌러 주세요.",
      warn: true,
      ready: true
    };
  return { text: `${named} ⚠ 누가 남겼는지 확인하지 못함 — 요청한 분께 직접 물어본 뒤 반영해 주세요`, warn: true, ready: true };
}

/**
 * 담당자 바꾸기 창을 다시 열었을 때 내가 이미 남긴 인수인계 요청 안내(R3U-5). 없으면 undefined.
 * apply = 그 창이 명단을 설정에 끼우는 함수(어느 칸인지 알아내는 데 씀)
 */
export function pendingRequestNote(
  requests: { path: string[]; want: IPerson[]; byMail: string; at: string }[],
  settings: IAppSettings,
  apply: (s: IAppSettings, l: IPerson[]) => IAppSettings,
  myMail: string
): string | undefined {
  const me = String(myMail || '').trim().toLowerCase();
  if (!me) return undefined;
  const probe = roleDiff(pickRoles(settings), pickRoles(apply(settings, [{ name: '\u0001', email: 'probe@invalid' }]))).map((d) => d.path.join('\u0001'));
  const mine = requests.filter((r) => r.byMail === me && probe.indexOf(r.path.join('\u0001')) >= 0);
  const r = mine[mine.length - 1];
  if (!r) return undefined;
  const d = new Date(r.at);
  const when = isNaN(d.getTime()) ? '앞서' : `${d.getMonth() + 1}월 ${d.getDate()}일에`;
  const now = (cleanPeople(getAt(pickRoles(settings), r.path)) || []).map((p) => p.name).join(', ') || '없음';
  const want = r.want.map((p) => p.name).join(', ') || '없음';
  return `${when} 남긴 요청(${now} → ${want})이 관리자 반영을 기다리고 있습니다. 새로 남기면 그 요청을 바꿉니다.`;
}
