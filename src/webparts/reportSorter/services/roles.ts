import { IAppConfig, IAppData, IAppSettings, IPerson, adminList, classChangeManagers, enrollManagers, m365Managers } from './config';
import { DUTY_KINDS, dutyManagers } from './duty';
import { deptList, deptManagers, withManagers } from './training';
import { deptSpaces } from './deptSpace';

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
      }))
  ];
}
