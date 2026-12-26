import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { IAppData, IAppSettings, saveSettingsAs } from '../services/config';
import { Graph, friendlyError, isStatus } from '../services/graph';
import { ALWAYS_BLOCKED_TEAMS, INoStudentTeam, cleanNoStudentTeams, isTeamId } from '../services/teamMembers';
import { shortName } from '../services/classify';
import { shortStamp } from '../services/dates';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';

/** 설정 파일 변경 기록 key */
export const NO_STUDENT_TEAMS_KEY = 'noStudentTeams';

/** 관리 화면에 보이는 기본(늘 막는) 팀 이름 */
const DEFAULT_NAME = '학교 전체 팀(대진고등학교)';

/** 더한 뒤 목록(같은 id면 이름만 바꿈). 잘못된 id면 undefined */
export function addNoStudentTeam(list: INoStudentTeam[], id: string, name?: string): INoStudentTeam[] | undefined {
  const t = id.trim();
  if (!isTeamId(t)) return undefined;
  const n = (name || '').trim();
  const row: INoStudentTeam = n ? { id: t, name: n } : { id: t };
  const at = list.findIndex((x) => x.id.toLowerCase() === t.toLowerCase());
  return at >= 0 ? list.map((x, i) => (i === at ? row : x)) : list.concat(row);
}

/** 뺀 뒤 목록 */
export function removeNoStudentTeam(list: INoStudentTeam[], id: string): INoStudentTeam[] {
  return list.filter((x) => x.id.toLowerCase() !== id.trim().toLowerCase());
}

const isDefault = (id: string): boolean => ALWAYS_BLOCKED_TEAMS.some((d) => d.toLowerCase() === id.trim().toLowerCase());

const GROUP_ID_RE = /[?&]groupId=([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i;
const TENANT_ID_RE = /[?&]tenantId=([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i;
const ANY_ID_RE = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/gi;

/**
 * 칸에 붙여 넣은 글에서 팀 id 뽑기(R12U-12·R13U-5): 팀즈 '팀 링크 가져오기' 주소를 통째로 붙여도 groupId= 뒤 값만 쓴다
 * (같은 주소의 tenantId= 값은 학교(테넌트) id라 팀이 아님, R13F-7).
 * groupId=가 없으면(Teams 관리 센터 › 팀 › 팀 관리 주소 …/teams/manage/{id} 등, R15F-4) tenantId= 값을 뺀 id 모양이 정확히 하나일 때 그것을 쓴다.
 * 둘 이상이거나 없으면 앞뒤 공백만 뗀 그대로(칸이 '팀 id 모양이 아님'으로 알림)
 */
export function teamIdFromText(v: string): string {
  let t = String(v || '');
  try {
    t = decodeURIComponent(t);
  } catch {
    /* 깨진 % 글자는 그대로 */
  }
  const m = GROUP_ID_RE.exec(t);
  if (m) return m[1];
  const tenant = TENANT_ID_RE.exec(t);
  const ids = (t.match(ANY_ID_RE) || []).map((x) => x.toLowerCase()).filter((x) => !tenant || x !== tenant[1].toLowerCase());
  const uniq = ids.filter((x, i) => ids.indexOf(x) === i);
  if (uniq.length === 1) {
    // 원래 대소문자 그대로 돌려준다(붙여 넣은 글 안의 그 id)
    const at = t.toLowerCase().indexOf(uniq[0]);
    return t.slice(at, at + uniq[0].length);
  }
  return t.trim();
}

/** 붙여 넣은 팀 링크의 tenantId= 값(없으면 undefined) */
export function tenantIdFromText(v: string): string | undefined {
  let t = String(v || '');
  try {
    t = decodeURIComponent(t);
  } catch {
    /* 그대로 */
  }
  const m = TENANT_ID_RE.exec(t);
  return m ? m[1].toLowerCase() : undefined;
}

/** 팀 id 칸 오류(R13U-5): 칠 때마다 빨갛게 하지 않고, 칸을 떠났거나 36자를 넘었을 때만 */
export function teamIdError(id: string, touched: boolean): string | undefined {
  const t = id.trim();
  if (!t || isTeamId(t)) return undefined;
  if (!touched && t.length <= 36) return undefined;
  return "팀 id 모양(8-4-4-4-12자리)이 아닙니다. 팀즈 '팀 링크 가져오기' 주소나 Teams 관리 센터의 팀 주소를 통째로 붙여 넣어도 됩니다";
}

/** 더하기 전 확인 결과(R13F-7): 실제 팀(그룹)인지 읽어 본다 */
export interface ITeamCheck {
  /** 더해도 되는지(못 찾으면 false) */
  ok: boolean;
  /** 읽은 그룹 이름(이름 메모가 비어 있으면 이것으로 채움) */
  name?: string;
  /** 화면에 보일 말(막을 때는 까닭, 더할 때는 덧말) */
  note?: string;
}

/**
 * 팀 id가 실제 팀(Microsoft 365 그룹)인지 확인(R13F-7). GET /groups/{id}(GroupMember.Read.All, 평소 권한).
 * - 없음(404): 막음. 붙여 넣은 링크의 tenantId와 같으면 '학교(테넌트) id를 넣었다'고 알림
 * - 팀이 아닌 그룹: 더하되 알림(그 그룹에도 학생을 넣지 않게 됨)
 * - 그 밖에 읽지 못함(권한·잠시 오류): 막는 쪽이라 더하되 확인하지 못했다고 알림
 */
export async function checkTeamId(graph: Pick<Graph, 'call'>, id: string, pasted?: string): Promise<ITeamCheck> {
  const tenant = pasted ? tenantIdFromText(pasted) : undefined;
  if (tenant && tenant === id.trim().toLowerCase())
    return { ok: false, note: "붙여 넣은 값은 학교(테넌트) id(tenantId=)입니다. 팀 링크의 groupId= 뒤 값을 넣어 주세요." };
  try {
    const g = await graph.call<{ id?: string; displayName?: string; resourceProvisioningOptions?: string[] }>(
      'GET',
      `/groups/${encodeURIComponent(id.trim())}?$select=id,displayName,resourceProvisioningOptions`
    );
    const team = !!g && (g.resourceProvisioningOptions || []).some((x) => String(x).toLowerCase() === 'team');
    return {
      ok: true,
      name: (g && g.displayName) || undefined,
      note: team ? undefined : '팀이 아닌 그룹입니다. 이 그룹에도 학생 계정을 넣지 않게 됩니다.'
    };
  } catch (e) {
    if (isStatus(e, 404) || isStatus(e, 400))
      return { ok: false, note: "그 id의 팀을 찾지 못했습니다. 팀즈 '팀 링크 가져오기' 주소의 groupId= 뒤 값인지 확인해 주세요(tenantId= 뒤 값이 아님)." };
    return { ok: true, note: `팀 이름을 확인하지 못했지만 막는 쪽이라 더했습니다(${friendlyError(e)}).` };
  }
}

/**
 * 관리 › 파일·연결 '🚫 학생을 넣을 수 없는 팀'(11회차 g4): '팀에 구성원 넣기'에서 고를 수 없고 넣기 직전에도 막는 팀(팀 id).
 * 학교 전체 팀은 기본으로 들어 있고 코드가 늘 막는다(여기서 뺄 수 없음). 설정 파일 noStudentTeams에 저장한다.
 * 13회차 g2: 빼기는 확인을 받고(막는 쪽을 푸는 일), 최근 변경을 보이고, 팀 링크를 통째로 붙여도 되고, 더할 때 실제 팀인지 읽어 본다
 */
export function AdminNoStudentTeams(props: { graph: Graph; data: IAppData; onSettings: (s: IAppSettings) => void }): React.ReactElement {
  const { data } = props;
  const saved = cleanNoStudentTeams(data.settings.noStudentTeams);
  const [id, setId] = React.useState('');
  const [pasted, setPasted] = React.useState('');
  const [touched, setTouched] = React.useState(false);
  const [name, setName] = React.useState('');
  const latestId = React.useRef(id);
  latestId.current = id;
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [confirm, confirmEl] = useConfirm();
  const bad = teamIdError(id, touched);
  type Row = { id: string; name?: string; fixed: boolean };
  const rows: Row[] = ALWAYS_BLOCKED_TEAMS.map((d): Row => {
    const s = saved.find((x) => x.id.toLowerCase() === d.toLowerCase());
    return { id: d, name: (s && s.name) || DEFAULT_NAME, fixed: true };
  }).concat(saved.filter((x) => !isDefault(x.id)).map((x): Row => ({ id: x.id, name: x.name, fixed: false })));
  const change = data.settings.changes && data.settings.changes[NO_STUDENT_TEAMS_KEY];

  const save = async (next: INoStudentTeam[], done: string, added?: { id: string; name: string }): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const s = await saveSettingsAs(props.graph, data, { ...data.settings, noStudentTeams: next }, NO_STUDENT_TEAMS_KEY, shortName(data.me.displayName));
      props.onSettings(s);
      audit('admin', '학생을 넣을 수 없는 팀 바꿈');
      setMsg({ ok: true, text: done });
      // 더한 팀의 칸만 비운다(다른 팀을 빼거나 저장하는 동안 적은 것은 그대로, R4B-3)
      if (added && latestId.current === added.id) {
        setId('');
        setPasted('');
        setTouched(false);
        setName((x) => (x === added.name ? '' : x));
      }
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  const add = async (): Promise<void> => {
    if (!isTeamId(id)) {
      setTouched(true);
      return;
    }
    setBusy(true);
    setMsg(undefined);
    const chk = await checkTeamId(props.graph, id, pasted);
    setBusy(false);
    if (!chk.ok) {
      setMsg({ ok: false, text: chk.note || '팀을 찾지 못했습니다.' });
      return;
    }
    const next = addNoStudentTeam(saved, id, name.trim() || chk.name);
    if (!next) return;
    await save(
      next,
      `팀을 더했습니다.${chk.note ? ` ${chk.note}` : ''} 학생을 넣는 화면들은 넣기 직전에 이 목록을 다시 읽어 바로 막고, '팀에 구성원 넣기' 창을 새로 열 때 고르기 목록에서도 뺍니다.`,
      { id, name }
    );
  };

  const remove = async (r: Row): Promise<void> => {
    const label = r.name || r.id;
    const ok = await confirm(
      `'${label}' 팀을 목록에서 뺄까요?\n• 빼면 그 팀이 수업 팀일 때 선생님이 학생을 넣을 수 있습니다.\n• 이미 앱을 열어 둔 선생님은 앱을 닫았다 다시 연 뒤부터 넣을 수 있습니다.`,
      '빼기',
      { safe: true }
    );
    if (!ok) return;
    await save(removeNoStudentTeam(saved, r.id), '팀을 뺐습니다. 이미 앱을 열어 둔 선생님은 앱을 닫았다 다시 연 뒤부터 그 팀에 학생을 넣을 수 있습니다.');
  };

  return (
    <div className={styles.personCard} style={{ marginTop: 12 }} data-no-student-teams="1">
      <div style={{ display: 'flex', gap: 8, alignItems: 'baseline', flexWrap: 'wrap' }}>
        <h4 style={{ marginTop: 0, marginBottom: 4 }}>🚫 학생을 넣을 수 없는 팀</h4>
        {change && (
          <span className={styles.muted} style={{ fontSize: 12 }} data-last-change="1">
            최근 변경: {change.by} · {change.at ? shortStamp(new Date(change.at)) : ''}
          </span>
        )}
      </div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        아래 팀에는 수업 팀이어도 학생 계정을 넣지 않습니다. 수업·분반 조회와 우리 반의 &apos;팀에 구성원 넣기&apos;에서 고를 수 없고, 학생 계정(M365) 엑셀·M365 간편 관리센터·실행기로
        학생을 그룹에 넣을 때도 막습니다. 교직원 계정과 다른 메일 그룹·보안 그룹은 그대로 넣을 수 있습니다. 학교 전체 팀은 기본으로 들어 있고 앱이 늘 막습니다(뺄 수 없음).
      </p>
      <p className={styles.muted}>
        팀 이름이 아니라 팀 id로 막으므로 이름이 바뀌어도 막힙니다. 팀즈에서 팀 이름 옆 … › &apos;팀 링크 가져오기&apos;로 복사한 주소를 아래 칸에 그대로 붙여 넣으면 groupId= 뒤 값을 씁니다.
        관리자가 구성원이 아닌 팀은 Teams 관리 센터 › 팀 › 팀 관리에서 그 팀을 연 주소를 통째로 붙여 넣어도 됩니다(주소 끝의 팀 id를 씀).
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>팀</th>
              <th>팀 id</th>
              <th>
                <span className={styles.srOnly}>빼기</span>
              </th>
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.id}>
                <td>{r.name || <span className={styles.muted}>(이름 메모 없음)</span>}</td>
                <td style={{ overflowWrap: 'anywhere', minWidth: 150 }}>{r.id}</td>
                <td>
                  {r.fixed ? (
                    <span className={styles.muted}>기본 · 늘 막음</span>
                  ) : (
                    <DefaultButton text="빼기" disabled={busy} ariaLabel={`${r.name || r.id} 빼기`} onClick={() => remove(r).catch(() => undefined)} />
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end', marginTop: 8 }}>
        <TextField
          label="팀 id 또는 팀 링크"
          placeholder="0000aaaa-11bb-22cc-33dd-444444eeeeee"
          value={id}
          onChange={(_, v) => {
            setPasted(v || '');
            setId(teamIdFromText(v || ''));
          }}
          onBlur={() => setTouched(true)}
          errorMessage={bad}
          styles={{ root: { minWidth: 280, flex: '1 1 280px' } }}
        />
        <TextField label="이름 메모(선택, 비우면 팀 이름)" value={name} onChange={(_, v) => setName(v || '')} styles={{ root: { minWidth: 160, flex: '1 1 160px' } }} />
        <PrimaryButton text={busy ? '확인 중...' : '더하기'} disabled={busy || !id.trim() || !isTeamId(id)} onClick={() => add().catch(() => setBusy(false))} />
      </div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {confirmEl}
    </div>
  );
}
