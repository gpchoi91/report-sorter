import * as React from 'react';
import { homonymKnown } from '../services/names';
import { IAppConfig, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { ITeacher } from '../services/teachers';
import { IScheduleGrid } from '../services/schedule';
import { loadSchedule } from '../services/scheduleSource';
import { ISubjectGroup, subjectTree, subjectTreeFromSetting } from '../services/subjects';

export type SubjectView = { groups: ISubjectGroup[]; missing: string[]; admin?: boolean } | null | undefined;

/**
 * 받는 선생님 고르기의 교과별 보기(채팅 보내기·특별실 예약 안내 등에서 함께 쓴다).
 * 관리자가 묶은 교과(settings.subjectGroups)가 있으면 그것, 없으면 교사 시간표로 만든다.
 * enabled가 false면 시간표를 읽지 않는다. undefined = 읽는 중, null = 못 읽음.
 */
export function useSubjects(graph: Graph, config: IAppConfig, data: IAppData, teachers: ITeacher[] | undefined, enabled: boolean = true): SubjectView {
  const set = data.settings.subjectGroups;
  const needGrid = enabled && !(set && set.length);
  const [grid, setGrid] = React.useState<IScheduleGrid | null>();
  React.useEffect(() => {
    if (!needGrid || grid !== undefined) return undefined;
    let live = true;
    loadSchedule(graph, config, data)
      .then((x) => live && setGrid(x.teacher || null))
      .catch(() => live && setGrid(null));
    return () => {
      live = false;
    };
  }, [graph, needGrid]);
  return React.useMemo<SubjectView>(() => {
    if (!teachers) return undefined;
    if (set && set.length) return subjectTreeFromSetting(set, teachers);
    return grid === undefined ? undefined : grid === null ? null : subjectTree(grid, teachers, homonymKnown(data));
  }, [grid, teachers, set]);
}
