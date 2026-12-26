import { Graph } from './graph';
import { IPerson } from './config';
import { failName } from './limits';

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

const key = (p: IPerson): string => (p.email || p.name).trim().toLowerCase();

/** 새로 들어온 사람만 */
export function addedPeople(before: IPerson[], after: IPerson[]): IPerson[] {
  const had = before.map(key);
  return after.filter((p) => had.indexOf(key(p)) < 0);
}

/**
 * 새 담당자에게 1:1 채팅으로 알린다. 자기 자신은 건너뛴다.
 * 돌려주는 값: 보낸 사람 수와 실패한 이름
 */
export async function notifyNewManagers(
  graph: Graph,
  me: { id: string; displayName: string },
  added: IPerson[],
  o: { role: string; appName: string; appLink?: string; byName: string }
): Promise<{ sent: number; failed: string[] }> {
  let sent = 0;
  const failed: string[] = [];
  for (const p of added) {
    try {
      const u = await graph.findUser(p.email, p.name);
      if (!u) throw new Error('not found');
      if (u.id === me.id) continue;
      const html = [
        `<b>👋 ${esc(p.name)} 선생님, ${esc(o.role)}로 지정되셨습니다.</b><br>`,
        `${esc(o.byName)} 선생님이 ${esc(o.appName)} 앱에서 지정했습니다.<br>`,
        o.appLink ? `👉 <a href="${esc(o.appLink)}">${esc(o.appName)}에서 맡은 기능 열기</a><br>` : '',
        `<br><i>※ ${esc(o.appName)} 앱에서 자동으로 보낸 메시지입니다. 답장하지 않으셔도 됩니다.</i>`
      ].join('');
      await graph.sendOneOnOne(me.id, u.id, html);
      sent++;
    } catch (e) {
      failed.push(failName(p.name, e));
    }
  }
  return { sent, failed };
}

/** 담당자 설정 키 → 알림 링크로 열 기능 */
export function managerFeature(settingsKey: string): string {
  if (settingsKey === 'admins') return 'admin';
  if (settingsKey === 'classChangeManagers') return 'classChange';
  if (settingsKey.indexOf('enrollment') === 0) return 'enrollment';
  if (settingsKey.indexOf('duty') === 0) return 'duty';
  // 부서 관리자: 알림 링크는 그 부서 공간으로('dept:{id}')
  if (settingsKey.indexOf('deptSpaces.') === 0) return `dept:${settingsKey.slice('deptSpaces.'.length)}`;
  return settingsKey.split('.')[0];
}
