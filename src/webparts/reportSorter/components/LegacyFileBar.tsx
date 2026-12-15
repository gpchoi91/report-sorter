import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType } from '@fluentui/react';
import { IAppConfig, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { ITaskConfig, TASK_FILE } from '../services/graphRunner';
import { ILegacyEdit, findLegacyEdits, legacyEditLine, legacyEditParts } from '../services/legacyWatch';
import { readJson } from '../services/store';
import { ExternalFluentLink } from './ExternalLink';

/** 이 기기에서 '확인했습니다'를 누른 때까지의 고침은 다시 알리지 않는다(더 늦게 고치면 또 알림) */
const SEEN_KEY = 'rs.legacyEditSeen';
const seenAt = (): number => {
  try {
    return Date.parse(window.localStorage.getItem(SEEN_KEY) || '') || 0;
  } catch {
    return 0;
  }
};

/**
 * 관리 첫 화면: 예전 학생 파일이 통합 자료로 바꾼 뒤에 고쳐졌으면 어느 파일이 언제 고쳐졌는지 알린다(R8F-3).
 * 파일 이름·고친 때·고친 분만 읽고 내용은 받지 않으며, 파일을 고치거나 옮기지 않는다
 */
export function LegacyFileBar(props: { graph: Graph; data: IAppData; config: IAppConfig }): React.ReactElement {
  const { graph, data, config } = props;
  const [edits, setEdits] = React.useState<ILegacyEdit[]>([]);
  React.useEffect(() => {
    let live = true;
    readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE)
      .catch(() => undefined)
      .then((t) => findLegacyEdits(graph, config, data.settings, data.rosterDriveId, t && t.rosterFile))
      .then((e) => live && setEdits(e.filter((x) => Date.parse(x.at) > seenAt())))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, config, data.settings, data.settingsLoc, data.rosterDriveId]);
  const parts = legacyEditParts(edits);
  // 알릴 것이 없으면 빈 조각(null 대신)
  if (!parts) return <></>;
  const seen = (): void => {
    try {
      window.localStorage.setItem(SEEN_KEY, edits[0].at);
    } catch {
      // 이 기기에 적지 못하면 다음에 또 알림
    }
    setEdits([]);
  };
  return (
    <MessageBar
      messageBarType={MessageBarType.severeWarning}
      isMultiline
      styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}
      actions={<DefaultButton text="확인했습니다" title="이 기기에서 이 알림을 닫습니다. 예전 파일이 또 고쳐지면 다시 알립니다." onClick={seen} />}
    >
      {parts.head}
      {/* 파일 이름마다 그 파일을 여는 링크(새 창, R9U-7). 주소가 https가 아니면 글만 */}
      {edits.map((e, i) => (
        <React.Fragment key={`${e.name}|${e.at}|${i}`}>
          {i ? ', ' : ''}
          {e.webUrl && /^https:\/\//i.test(e.webUrl) ? (
            <ExternalFluentLink href={e.webUrl}>
              {legacyEditLine(e)}
            </ExternalFluentLink>
          ) : (
            legacyEditLine(e)
          )}
        </React.Fragment>
      ))}
      {parts.tail}
    </MessageBar>
  );
}
