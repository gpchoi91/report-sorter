import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData, IAppSettings, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { ALWAYS_BLOCKED_TEAMS, CLASS_TEAM_NOTE, INoStudentTeam, cleanNoStudentTeams, isTeamId } from '../services/teamMembers';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';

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

/**
 * 관리 › 파일·연결 '🚫 학생을 넣을 수 없는 팀'(11회차 g4): '팀에 구성원 넣기'에서 고를 수 없고 넣기 직전에도 막는 팀(팀 id).
 * 학교 전체 팀은 기본으로 들어 있고 코드가 늘 막는다(여기서 뺄 수 없음). 설정 파일 noStudentTeams에 저장한다
 */
export function AdminNoStudentTeams(props: { graph: Graph; data: IAppData; onSettings: (s: IAppSettings) => void }): React.ReactElement {
  const { data } = props;
  const saved = cleanNoStudentTeams(data.settings.noStudentTeams);
  const [id, setId] = React.useState('');
  const [name, setName] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const bad = !!id.trim() && !isTeamId(id);
  type Row = { id: string; name?: string; fixed: boolean };
  const rows: Row[] = ALWAYS_BLOCKED_TEAMS.map((d): Row => {
    const s = saved.find((x) => x.id.toLowerCase() === d.toLowerCase());
    return { id: d, name: (s && s.name) || DEFAULT_NAME, fixed: true };
  }).concat(saved.filter((x) => !isDefault(x.id)).map((x): Row => ({ id: x.id, name: x.name, fixed: false })));

  const save = async (next: INoStudentTeam[], what: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const s = await saveSettingsAs(props.graph, data, { ...data.settings, noStudentTeams: next }, NO_STUDENT_TEAMS_KEY, shortName(data.me.displayName));
      props.onSettings(s);
      audit('admin', '학생을 넣을 수 없는 팀 바꿈');
      setMsg({ ok: true, text: `${what}. 학생을 넣는 화면들은 넣기 직전에 이 목록을 다시 읽어 바로 막습니다.` });
      setId('');
      setName('');
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  const add = (): void => {
    const next = addNoStudentTeam(saved, id, name);
    if (!next) return;
    save(next, '팀을 더했습니다').catch(() => undefined);
  };

  return (
    <div className={styles.personCard} style={{ marginTop: 12 }} data-no-student-teams="1">
      <h4 style={{ marginTop: 0 }}>🚫 학생을 넣을 수 없는 팀</h4>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        수업·분반 조회와 우리 반의 &apos;팀에 구성원 넣기&apos;는 수업 팀(Teams &apos;팀 만들기&apos; › &apos;수업&apos;)만 고를 수 있습니다. {CLASS_TEAM_NOTE} 아래 팀은 수업 팀이어도 고를 수 없고,
        넣기 직전에도 막습니다. 팀 이름이 아니라 팀 id로 막으므로 이름이 바뀌어도 막힙니다. 팀 id는 Teams에서 팀 이름 옆 … › &apos;팀 링크 가져오기&apos; 주소의
        groupId= 뒤 값입니다. 학교 전체 팀은 기본으로 들어 있고 앱이 늘 막습니다(뺄 수 없음).
        학생 계정(M365) 엑셀·M365 간편 관리센터·실행기로 학생을 그룹에 넣을 때도 이 팀에는 넣지 않습니다(교직원 계정과 다른 메일 그룹·보안 그룹은 그대로 넣을 수 있음).
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>팀</th>
              <th>팀 id</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.id}>
                <td>{r.name || <span className={styles.muted}>(이름 메모 없음)</span>}</td>
                <td style={{ overflowWrap: 'anywhere' }}>{r.id}</td>
                <td>
                  {r.fixed ? (
                    <span className={styles.muted}>기본 · 늘 막음</span>
                  ) : (
                    <DefaultButton text="빼기" disabled={busy} onClick={() => save(removeNoStudentTeam(saved, r.id), '팀을 뺐습니다').catch(() => undefined)} />
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end', marginTop: 8 }}>
        <TextField
          label="팀 id"
          placeholder="0000aaaa-11bb-22cc-33dd-444444eeeeee"
          value={id}
          onChange={(_, v) => setId(v || '')}
          errorMessage={bad ? '팀 id 모양(8-4-4-4-12자리)이 아닙니다' : undefined}
          styles={{ root: { minWidth: 280, flex: '1 1 280px' } }}
        />
        <TextField label="이름 메모(선택)" value={name} onChange={(_, v) => setName(v || '')} styles={{ root: { minWidth: 160, flex: '1 1 160px' } }} />
        <PrimaryButton text="더하기" disabled={busy || !id.trim() || bad} onClick={add} />
      </div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
    </div>
  );
}
