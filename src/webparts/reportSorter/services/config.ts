import { Graph } from './graph';
import { IHomeroom, IStudent } from './classify';
import { parseHomerooms, parseStudents } from './roster';
import { loadWorkbook, sheetToRows } from './excelSplit';

export interface IAppConfig {
  /** 보고서를 저장할 사이트 */
  siteUrl: string;
  /** 사이트 '문서' 라이브러리 안의 최상위 폴더 */
  rootFolder: string;
  /** 명단 엑셀이 있는 사이트(비우면 siteUrl) */
  rosterSiteUrl?: string;
  /** '문서' 라이브러리 기준 명단 엑셀 경로 */
  rosterFilePath: string;
  homeroomSheet: string;
  studentSheet: string;
}

export const DEFAULT_CONFIG: IAppConfig = {
  siteUrl: 'https://sen1098.sharepoint.com/sites/2026_-wetab',
  rootFolder: '17. 학생보고서',
  rosterFilePath:
    '00. DJ, Home/01. DJ/10. 교육정보부/학생계정/구글 및 MS 학생 계정(구글, MS 계정 동일함)/대진고 학생 계정 정리 및 선택과목 분반 정리(구글, MS).xlsx',
  homeroomSheet: '담임 명단',
  studentSheet: '계정'
};

export interface IAppData {
  driveId: string;
  rosterDriveId: string;
  homerooms: IHomeroom[];
  students: IStudent[];
  me: { id: string; displayName: string; mail?: string; userPrincipalName: string };
  myClass?: IHomeroom;
}

export async function loadAppData(graph: Graph, cfg: IAppConfig): Promise<IAppData> {
  const siteId = await graph.getSiteId(cfg.siteUrl);
  const driveId = await graph.getDefaultDriveId(siteId);
  const rosterDriveId =
    cfg.rosterSiteUrl && cfg.rosterSiteUrl !== cfg.siteUrl
      ? await graph.getDefaultDriveId(await graph.getSiteId(cfg.rosterSiteUrl))
      : driveId;

  const [me, buf] = await Promise.all([graph.me(), graph.download(rosterDriveId, cfg.rosterFilePath)]);
  const wb = await loadWorkbook(cfg.rosterFilePath, buf);
  const rowsOf = (sheet: string): string[][] => {
    const ws = wb.getWorksheet(sheet);
    if (!ws) throw new Error(`명단 엑셀에 '${sheet}' 시트가 없습니다.`);
    return sheetToRows(ws);
  };
  const homerooms = parseHomerooms(rowsOf(cfg.homeroomSheet));
  const students = parseStudents(rowsOf(cfg.studentSheet));

  const myMail = (me.mail || me.userPrincipalName || '').toLowerCase();
  const myClass =
    homerooms.find((h) => h.teacherEmail && h.teacherEmail.toLowerCase() === myMail) ||
    homerooms.find((h) => !h.teacherEmail && h.teacherName === me.displayName);

  return { driveId, rosterDriveId, homerooms, students, me, myClass };
}
