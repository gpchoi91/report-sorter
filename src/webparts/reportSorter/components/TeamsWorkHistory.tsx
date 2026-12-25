import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { audit } from '../services/audit';
import { IAppConfig, IAppData, myClasses } from '../services/config';
import { appHomonyms, homonymLinks, permissionWho } from '../services/names';
import { useSchoolAccounts } from './useSchoolAccounts';
import { Graph } from '../services/graph';
import { classKey, currentSchoolYear, toStudentId } from '../services/classify';
import { IClassResult } from '../services/processor';
import { IUploadHistory, addHistoryMore } from '../services/history';
import { featureLink } from '../services/enrollment';
import { refFromId } from '../services/participants';
import { IWorkChange, IWorkRecord, savedOk, sendWorkChanges } from '../services/teamsWork';
import { IWorkPicked, WorkMore } from './TeamsWork';

/** 올린 기록에 둘 과제 정보. 저장에 실패한 반의 학생은 빼서 '새로 낸 것 확인'에 다시 나오게 */
export function workRecord(w: IWorkPicked, results: IClassResult[]): IWorkRecord {
  const bad = new Set(results.filter((r) => !savedOk(r)).map((r) => classKey(r.grade, r.cls)));
  const sent: { [id: string]: string } = {};
  Object.keys(w.result.sent).forEach((id) => {
    const ref = refFromId(id);
    if (ref && !bad.has(classKey(ref.grade, ref.cls))) sent[id] = w.result.sent[id];
  });
  return { classId: w.team.id, team: w.team.displayName, assignmentId: w.assignment.id, title: w.assignment.title, due: w.assignment.due, sent };
}

/** 팀즈 과제로 보낸 기록 한 건: 그 뒤 새로 내거나 고쳐 낸 학생만 더 보낸다 */
export function WorkHistory(props: { data: IAppData; graph: Graph; config: IAppConfig; appLink?: string; entry: IUploadHistory; user: string; onDone: (list: IUploadHistory[]) => void }): React.ReactElement | null {
  const { data, graph, config, entry } = props;
  const school = useSchoolAccounts();
  if (!entry.work) return null;
  // 지난 학년도 과제: 학생 명단이 바뀌어 다른 학생으로 맞춰질 수 있어 막는다
  if (entry.year !== currentSchoolYear()) return <p className={styles.muted}>📘 팀즈 과제 · 지난 학년도 기록이라 더 보낼 수 없습니다.</p>;
  const send = async (list: IWorkChange[], onStatus: (s: string) => void): Promise<{ sent: IWorkChange[]; errors: string[] }> => {
    const r = await sendWorkChanges(
      {
        graph,
        driveId: data.driveId,
        rootFolder: config.rootFolder,
        year: entry.year,
        activity: entry.activity,
        homerooms: data.homerooms,
        me: data.me,
        meta: entry.meta,
        appLink: featureLink(props.appLink, 'homeroom'),
        myClasses: myClasses(data.homerooms, data.me, undefined, permissionWho(data, school ? { school } : {})),
        homonyms: appHomonyms(data),
        links: homonymLinks(data.settings)
      },
      list,
      onStatus
    );
    if (r.sent.length) {
      const sent: { [id: string]: string } = {};
      r.sent.forEach((c) => (sent[toStudentId(c.student)] = c.at));
      props.onDone(addHistoryMore(props.user, entry.at, entry.activity, sent, r.results.reduce((n, x) => n + x.uploaded, 0)));
      audit('upload', '팀즈 과제에서 더 보냄', r.sent.length, `${entry.activity} (${r.sent.length}명)`);
    }
    return { sent: r.sent, errors: r.errors };
  };
  return <WorkMore graph={graph} data={data} rec={entry.work} onSend={send} />;
}
