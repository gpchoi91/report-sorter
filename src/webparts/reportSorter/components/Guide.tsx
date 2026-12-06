import * as React from 'react';
import { Link } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { userGet, userSet } from '../services/store';
import { IGuideLine, ITexts, resolveGuide, richParts, visibleLines } from '../services/guides';

/** 안내 상자가 알아야 할 것: 관리자가 고친 설명, 관리자인지, 처음 화면에 보이는 기능 */
export interface IGuideContext {
  texts?: ITexts;
  admin: boolean;
  visible?: (feature: string) => boolean;
}

export const GuideContext = React.createContext<IGuideContext>({ admin: false });

/** '**굵게**'를 굵은 글씨로 */
export function Rich({ text }: { text: string }): React.ReactElement {
  return (
    <>
      {richParts(text).map((p, i) => (p.b ? <b key={i}>{p.t}</b> : <React.Fragment key={i}>{p.t}</React.Fragment>))}
    </>
  );
}

function readOn(): boolean {
  return userGet('help') !== false;
}

/** 설명 켜고 끄기(내 설정 파일에 기억). 처음에는 켜져 있다 */
export function useHelp(): [boolean, (on: boolean) => void] {
  const [on, setOn] = React.useState(readOn);
  React.useEffect(() => {
    const h = (): void => setOn(readOn());
    window.addEventListener('reportSorter.help', h);
    return () => window.removeEventListener('reportSorter.help', h);
  }, []);
  const set = (v: boolean): void => {
    userSet('help', v);
    setOn(v);
    window.dispatchEvent(new Event('reportSorter.help'));
  };
  return [on, set];
}

export function HelpToggle(): React.ReactElement {
  const [on, set] = useHelp();
  return (
    <button type="button" className={styles.navBtn} onClick={() => set(!on)} title={on ? '안내 상자를 숨깁니다' : '안내 상자를 다시 보여 줍니다'}>
      {on ? '🙈' : '💡'} <span className={styles.navText}>{on ? '설명 숨기기' : '설명 보기'}</span>
    </button>
  );
}

interface IGuideProps {
  /** services/guides.ts의 안내 id. 관리자가 ⚙️ 관리 › 설명 고치기에서 고친 글이 있으면 그것을 보여 준다 */
  id?: string;
  /** 이 기능의 담당자인지('관리자·담당자' 줄을 보일지) */
  manager?: boolean;
  /** id 없이 직접 쓸 때 */
  title?: string;
  children?: React.ReactNode;
}

/** 안내 상자 속 글(머리 글·줄·끝 글). 설명 고치기의 미리 보기에서도 쓴다 */
export function GuideText({ intro, lines, foot, ordered }: { intro?: string; lines: IGuideLine[]; foot?: string; ordered?: boolean }): React.ReactElement {
  const List = ordered ? 'ol' : 'ul';
  return (
    <>
      {intro && intro.trim() && (
        <p>
          <Rich text={intro} />
        </p>
      )}
      {lines.length > 0 && (
        <List>
          {lines.map((l, i) => (
            <li key={i}>
              <Rich text={l.text} />
            </li>
          ))}
        </List>
      )}
      {foot && foot.trim() && (
        <p className={styles.muted}>
          <Rich text={foot} />
        </p>
      )}
    </>
  );
}

/** 단계마다 보여 주는 안내 상자 */
export function Guide({ id, manager, title, children }: IGuideProps): React.ReactElement | null {
  const [on, set] = useHelp();
  const ctx = React.useContext(GuideContext);
  if (!on) return null;
  const g = id ? resolveGuide(id, ctx.texts) : undefined;
  const lines = g ? visibleLines(g.lines, { admin: ctx.admin, manager: !!manager, visible: ctx.visible }) : [];
  if (g && !lines.length && !(g.intro || '').trim() && !(g.foot || '').trim()) return null;
  return (
    <div className={styles.guide} role="note">
      <div className={styles.guideHead}>
        <strong>💡 {g ? g.title : title}</strong>
        <Link onClick={() => set(false)}>숨기기</Link>
      </div>
      <div className={styles.guideBody}>{g ? <GuideText intro={g.intro} lines={lines} foot={g.foot} ordered={g.ordered} /> : children}</div>
    </div>
  );
}
