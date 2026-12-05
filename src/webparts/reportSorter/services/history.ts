import { IClassResult } from './processor';

/** 이 브라우저(이 교사)가 올린 기록. 서버가 아닌 브라우저에만 저장한다 */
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
    folderUrl?: string;
    notified: boolean | 'self';
    errors: number;
  }[];
}

const KEY = 'reportSorter.history';
const MAX = 50;

function keyFor(user: string): string {
  return `${KEY}.${user.toLowerCase()}`;
}

export function loadHistory(user: string): IUploadHistory[] {
  try {
    const raw = localStorage.getItem(keyFor(user));
    const list = raw ? (JSON.parse(raw) as IUploadHistory[]) : [];
    return Array.isArray(list) ? list : [];
  } catch {
    return [];
  }
}

export function addHistory(user: string, year: number, activity: string, results: IClassResult[]): IUploadHistory[] {
  const entry: IUploadHistory = {
    at: new Date().toISOString(),
    year,
    activity,
    fileCount: results.reduce((n, r) => n + r.uploaded, 0),
    classes: results.map((r) => ({
      grade: r.grade,
      cls: r.cls,
      teacher: r.teacher,
      uploaded: r.uploaded,
      students: r.students.length,
      folderUrl: r.folderUrl,
      notified: r.notified,
      errors: r.errors.length
    }))
  };
  const list = [entry, ...loadHistory(user)].slice(0, MAX);
  try {
    localStorage.setItem(keyFor(user), JSON.stringify(list));
  } catch {
    /* 저장 공간이 없거나 막힌 경우 무시 */
  }
  return list;
}

export function removeHistory(user: string, at: string, activity: string): IUploadHistory[] {
  const list = loadHistory(user).filter((h) => !(h.at === at && h.activity === activity));
  try {
    localStorage.setItem(keyFor(user), JSON.stringify(list));
  } catch {
    /* 무시 */
  }
  return list;
}

export function clearHistory(user: string): void {
  try {
    localStorage.removeItem(keyFor(user));
  } catch {
    /* 무시 */
  }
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
