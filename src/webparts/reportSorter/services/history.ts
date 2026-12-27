import { IClassResult } from './processor';
import { IActivityMeta } from './processor';
import { userGet, userSet } from './store';
import type { IWorkRecord } from './teamsWork';

/** 이 선생님이 올린 기록. 앱 설정 폴더의 내 설정 파일에 저장한다(예전에는 브라우저) */
export interface IUploadHistory {
  at: string; // ISO
  year: number;
  activity: string;
  fileCount: number;
  classes: {
    grade: number;
    cls: number;
    teacher?: string;
    uploaded: number;
    students: number;
    /** 활동 참여·보고서 미제출 학생 수 */
    missing?: number;
    folderUrl?: string;
    notified: boolean | 'self';
    errors: number;
  }[];
  /** 팀즈 과제에서 가져온 활동: 어느 과제인지와 보낸 학생(학번·낸 때만). '새로 낸 것 확인'에 쓴다 */
  work?: IWorkRecord;
  /** work가 있을 때: 나중에 더 보낼 때도 같은 설명·영역으로 */
  meta?: IActivityMeta;
}

const MAX = 50;
/** 과제 정보(학생마다 한 줄)는 최근 것만 남긴다: 내 설정 파일이 커지지 않게 */
const MAX_WORK = 12;

/** 오래된 기록의 과제 정보를 뺀다(기록 줄은 그대로) */
function trimWork(list: IUploadHistory[]): IUploadHistory[] {
  let n = 0;
  return list.map((h) => {
    if (!h.work || ++n <= MAX_WORK) return h;
    const out = { ...h };
    delete out.work;
    delete out.meta;
    return out;
  });
}

export function loadHistory(_user: string): IUploadHistory[] {
  const list = userGet('history');
  return Array.isArray(list) ? (list as IUploadHistory[]) : [];
}

function store(list: IUploadHistory[]): void {
  userSet('history', list);
}

export function addHistory(user: string, year: number, activity: string, results: IClassResult[], work?: IWorkRecord, meta?: IActivityMeta): IUploadHistory[] {
  const entry: IUploadHistory = {
    at: new Date().toISOString(),
    year,
    activity,
    // 다시 시도해 이미 저장돼 있던 파일도 이 활동의 파일로 센다
    fileCount: results.reduce((n, r) => n + r.uploaded + (r.already || 0), 0),
    classes: results.map((r) => ({
      grade: r.grade,
      cls: r.cls,
      teacher: r.teacher,
      uploaded: r.uploaded,
      students: r.students.length,
      missing: (r.missing || []).length || undefined,
      folderUrl: r.folderUrl,
      notified: r.notified,
      errors: r.errors.length
    })),
    ...(work ? { work, meta } : {})
  };
  const list = trimWork([entry, ...loadHistory(user)].slice(0, MAX));
  store(list);
  return list;
}

/** 팀즈 과제 기록에 나중에 더 보낸 학생을 더한다 */
export function addHistoryMore(user: string, at: string, activity: string, sent: { [id: string]: string }, files: number, marks: IWorkRecord['files'] = {}): IUploadHistory[] {
  const n = Object.keys(sent).length;
  const list = loadHistory(user).map((h) =>
    h.at === at && h.activity === activity && h.work
      ? { ...h, fileCount: h.fileCount + files, work: { ...h.work, sent: { ...h.work.sent, ...sent }, files: { ...h.work.files, ...marks }, more: [...(h.work.more || []), { at: new Date().toISOString(), n }].slice(-5) } }
      : h
  );
  store(list);
  return list;
}

export function removeHistory(user: string, at: string, activity: string): IUploadHistory[] {
  const list = loadHistory(user).filter((h) => !(h.at === at && h.activity === activity));
  store(list);
  return list;
}

export function clearHistory(_user: string): void {
  store([]);
}

/** 두 활동명이 비슷한지(띄어쓰기·대소문자·기호 무시 후 포함 관계 또는 편집거리 1~2) */
export function normalizeName(s: string): string {
  return s.toLowerCase().replace(/[\s_\-·.,()[\]{}]/g, '');
}

function editDistance(a: string, b: string): number {
  if (Math.abs(a.length - b.length) > 2) return 3;
  const dp: number[] = [];
  for (let j = 0; j <= b.length; j++) dp[j] = j;
  for (let i = 1; i <= a.length; i++) {
    let prev = dp[0];
    dp[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const tmp = dp[j];
      dp[j] = Math.min(dp[j] + 1, dp[j - 1] + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = tmp;
    }
  }
  return dp[b.length];
}

/** 입력한 활동명과 비슷하지만 똑같지는 않은 기존 활동명들 */
export function similarNames(input: string, existing: string[]): string[] {
  const n = normalizeName(input);
  if (n.length < 2) return [];
  return existing.filter((e) => {
    if (e === input.trim()) return false;
    const m = normalizeName(e);
    if (m === n) return true;
    if (m.length >= 3 && n.length >= 3 && (m.includes(n) || n.includes(m))) return true;
    return Math.min(m.length, n.length) >= 4 && editDistance(m, n) <= 2;
  });
}
