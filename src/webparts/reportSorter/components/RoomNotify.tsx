import * as React from 'react';
import { Checkbox, Link, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { ITeacher, loadSavedGroups, loadTeacherList, teacherSource } from '../services/teachers';
import { RecipientPicker } from './RecipientPicker';
import { useSubjects } from './useSubjects';

export interface IRoomNotify {
  on: boolean;
  ids: string[];
  note: string;
}

/** 특별실 예약 창의 '선생님께 안내 채팅 보내기'(기본 끔). 켜면 받는 선생님 고르기가 펼쳐진다 */
export function RoomNotify(p: {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  value: IRoomNotify;
  onChange: (v: IRoomNotify) => void;
  onTeachers: (t: ITeacher[]) => void;
  busy: boolean;
  /** 자동으로 만든 안내 문구(덧붙일 말 포함) 미리 보기 */
  preview: string;
}): React.ReactElement {
  const { graph, config, data, value } = p;
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  /** '다시 시도'를 누른 횟수 */
  const [tries, setTries] = React.useState(0);
  const subjects = useSubjects(graph, config, data, teachers, value.on);
  React.useEffect(() => {
    if (!value.on || teachers) return;
    setErr(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then((t) => {
        setTeachers(t);
        p.onTeachers(t);
      })
      .catch((e: Error) => setErr(friendlyError(e)));
  }, [value.on, tries]);
  return (
    <div style={{ marginTop: 12 }}>
      <Checkbox label="선생님들께 예약 안내 채팅 보내기" checked={value.on} disabled={p.busy} onChange={(_, c) => p.onChange({ ...value, on: !!c })} />
      {value.on && (
        <div style={{ marginTop: 8 }}>
          <TextField
            label="덧붙일 말(선택)"
            placeholder="자동 안내 문구 아래에 붙습니다. 예: 실험 준비물은 제가 챙기겠습니다."
            multiline
            rows={2}
            value={value.note}
            disabled={p.busy}
            onChange={(_, v) => p.onChange({ ...value, note: v || '' })}
          />
          <div className={styles.muted} style={{ margin: '8px 0 4px', fontSize: 12 }}>
            보낼 안내 미리 보기(특별실·날짜·교시·용도는 자동으로 들어갑니다)
          </div>
          <div className={styles.roomPreview} dangerouslySetInnerHTML={{ __html: p.preview }} />
          <div style={{ marginTop: 12 }} />
          {err && (
            <p className={styles.badText}>
              선생님 명단을 읽지 못했습니다: {err} <Link onClick={() => setTries((n) => n + 1)}>다시 시도</Link>
            </p>
          )}
          {!teachers && !err && <Spinner size={SpinnerSize.small} label="선생님 명단 읽는 중..." />}
          {teachers && (
            <RecipientPicker
              teachers={teachers}
              homerooms={data.homerooms}
              myId={data.me.id}
              selected={value.ids}
              onChange={(ids) => p.onChange({ ...value, ids })}
              busy={p.busy}
              saved={loadSavedGroups(data.me.id)}
              deptGroups={data.settings.deptGroups}
              showSubjects
              subjects={subjects}
              title={<>받는 선생님 {value.ids.length ? `${value.ids.length}명` : ''}</>}
            />
          )}
        </div>
      )}
    </div>
  );
}
