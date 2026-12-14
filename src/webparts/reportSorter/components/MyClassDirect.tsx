import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IMyClassCtx } from './MyClassView';
import { DirectChatView } from './DirectChatView';
import { ITeacher } from '../services/teachers';
import { friendlyError } from '../services/graph';
import { isActive } from '../services/myClass';

/**
 * 우리 반 › 채팅 보내기 › 💬 학생과 1:1 대화(1.75.0 사용자 요청).
 * 선생님께 채팅 보내기의 1:1 대화 화면을 그대로 쓰고, 목록에는 우리 반 학생(계정이 있는 학생)만 번호 순으로 넣는다.
 */
export function MyClassDirect({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { graph, data, hr } = ctx;
  const all = ctx.students.filter((s) => isActive(s) && !!s.email && s.email.indexOf('@') > 0);
  // 학생 정보·학적변동을 다시 읽어도 같은 학생이면 다시 찾지 않는다(열어 둔 대화·쓰던 글이 사라지지 않게)
  const sig = all.map((s) => `${s.num}|${s.name}|${s.email}`).join(',');
  const list = React.useMemo(() => all, [sig]);
  const [people, setPeople] = React.useState<ITeacher[] | undefined>();
  const [missing, setMissing] = React.useState<string[]>([]);
  const [err, setErr] = React.useState<string | undefined>();
  const [n, setN] = React.useState(0);
  React.useEffect(() => {
    let alive = true;
    setErr(undefined);
    setMissing([]);
    // 학생 목록(반)이 바뀌면 예전 반 학생을 비운다(C-17: 새 목록을 받기 전에 다른 반 학생에게 보내지 않게). 늦게 온 예전 응답은 alive로 버림
    setPeople(undefined);
    const out: (ITeacher | undefined)[] = new Array(list.length);
    const miss: string[] = [];
    let i = 0;
    const fail: unknown[] = [];
    const worker = async (): Promise<void> => {
      while (i < list.length) {
        const k = i++;
        const s = list[k];
        try {
          const u = await graph.findUser(s.email);
          if (u) out[k] = { id: u.id, name: s.name, displayName: u.displayName || s.name, email: s.email!, dept: `${s.num}번`, title: '' };
          else miss.push(s.name);
        } catch (e) {
          fail.push(e);
          miss.push(s.name);
        }
      }
    };
    Promise.all([worker(), worker(), worker(), worker()])
      .then(() => {
        if (!alive) return;
        // 모두 실패했을 때만 오류(한두 명 실패는 '계정을 찾지 못한 학생'으로)
        if (fail.length && fail.length === list.length) {
          setErr(friendlyError(fail[0]));
          return;
        }
        setPeople(out.filter((x): x is ITeacher => !!x));
        setMissing(miss);
      })
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [list, n, graph]);
  const noMail = ctx.students.filter((s) => isActive(s) && !(s.email && s.email.indexOf('@') > 0)).length;
  return (
    <div style={{ marginTop: 8 }}>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          학생 계정을 찾지 못했습니다. {err}{' '}
          <button type="button" className={styles.linkBtn} onClick={() => setN((x) => x + 1)}>
            다시 시도
          </button>
        </MessageBar>
      )}
      {!people && !err && <Spinner size={SpinnerSize.small} label="우리 반 학생 계정을 찾는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {(missing.length > 0 || noMail > 0) && (
        <p className={styles.muted}>
          {missing.length > 0 && `계정을 찾지 못한 학생: ${missing.join(', ')}. `}
          {noMail > 0 && `MS 계정을 찾지 못한 학생 ${noMail}명은 목록에 없습니다(관리자가 계정을 만들면 나옵니다).`}
        </p>
      )}
      {people && <DirectChatView key={`${hr.grade}-${hr.cls}`} graph={graph} data={data} config={ctx.config} appLink={ctx.appLink} teachers={people} student />}
    </div>
  );
}
