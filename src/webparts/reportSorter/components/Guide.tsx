import * as React from 'react';
import { Link, Pivot, PivotItem } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { tileVars } from './tint';
import { userGet, userSet } from '../services/store';
import { tabAfterCheck } from '../services/access';
import { HELPER_AGENT_LABEL, HELPER_AGENT_OUT, HELPER_AGENT_SHORT, HELPER_AGENT_TITLE, HELPER_AGENT_URL } from '../services/helperAgent';
import { ExternalLink } from './ExternalLink';
import { IGuideLine, ITexts, featureIntro, featureName, featureTabs, firstTab, resolveGuide, richParts, visibleLines } from '../services/guides';

/** 안내 상자가 알아야 할 것: 관리자가 고친 설명, 관리자인지, 처음 화면에 보이는 기능 */
export interface IGuideContext {
  texts?: ITexts;
  admin: boolean;
  visible?: (feature: string) => boolean;
  /** 기능 바로가기 링크(앱 주소를 모르면 undefined) */
  link?: (feature: string) => string | undefined;
  /** 기능 색(처음 화면 타일과 같은 색) */
  color?: (feature: string) => string | undefined;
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

/**
 * 상단 '🤖 도우미에게 묻기'(10회차 g7): Microsoft 365 Copilot에 공유한 학교 도우미를 새 창(탭)으로 연다.
 * Teams 탭 안에서는 a target=_blank가 열리지 않는 일이 있어(11회차 사용자 제보) 웹 앱이 넣어 준 app.openLink로
 * Teams가 바깥 브라우저에 열게 한다(ExternalLink: 실패하면 window.open, 그래도 안 되면 주소 복사 안내).
 * Teams 밖 웹·SPFx 웹 파트는 지금처럼 보통 링크(새 탭)
 */
export function AskHelperLink(): React.ReactElement {
  return (
    <ExternalLink className={styles.navBtn} href={HELPER_AGENT_URL} title={HELPER_AGENT_TITLE} ariaLabel={`${HELPER_AGENT_LABEL}(새 창)`}>
      {/* 좁은 화면에서도 '도우미'와 바깥 링크 표시(↗)는 남긴다(11회차 R11U-11) */}
      🤖 <span className={styles.navText}>{HELPER_AGENT_SHORT}</span>
      <span className={`${styles.navText} ${styles.navWide}`}>{HELPER_AGENT_LABEL.slice(HELPER_AGENT_SHORT.length)}</span> <span aria-hidden="true">{HELPER_AGENT_OUT}</span>
    </ExternalLink>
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

/** 관리자가 바꾼 이름까지 반영한 탭 이름 */
export function useTabName(feature: string, key: string): string {
  const ctx = React.useContext(GuideContext);
  const t = featureTabs(feature, ctx.texts).find((x) => x.key === key);
  return t ? t.name : key;
}

/** 처음 열릴 탭(관리자가 정한 순서에서 보이는 탭 중 맨 앞) */
export function useFirstTab(feature: string, show?: { [key: string]: boolean }): string {
  const ctx = React.useContext(GuideContext);
  return firstTab(feature, ctx.texts, show);
}

/**
 * 담당자 확인(학교 계정 목록 읽기)이 끝난 뒤 한 번: 사용자가 탭을 누르지 않았으면 처음 탭(first)으로 옮긴다(4회차 I2).
 * 돌려주는 함수는 사용자가 탭을 고를 때 쓴다(누른 뒤에는 옮기지 않음)
 */
export function useFirstTabAfterCheck(first: string, pending: boolean, tab: string, setTab: (t: string) => void): (t: string) => void {
  const touched = React.useRef(false);
  const waited = React.useRef(pending);
  React.useEffect(() => {
    const next = tabAfterCheck({ waited: waited.current, pending, touched: touched.current, tab, first });
    if (!pending) waited.current = false;
    if (next) setTab(next);
  }, [pending, first]);
  return (t: string) => {
    touched.current = true;
    setTab(t);
  };
}

/** 기능 안 탭 줄. 이름·순서는 관리자가 ⚙️ 관리 › 설명 고치기에서 바꾼다 */
export function FeaturePivot(p: {
  feature: string;
  selected: string;
  onSelect: (key: string) => void;
  /** false인 탭은 숨김 */
  show?: { [key: string]: boolean };
  /** 이름 뒤에 붙일 글(예: ' (3)') */
  suffix?: { [key: string]: string };
  icons?: { [key: string]: string };
  counts?: { [key: string]: number | undefined };
  headersOnly?: boolean;
  overflow?: boolean;
  /** 탭이 많으면 줄을 바꿔 모두 보이기(… 메뉴로 숨기지 않음) */
  wrap?: boolean;
}): React.ReactElement {
  const ctx = React.useContext(GuideContext);
  const tabs = featureTabs(p.feature, ctx.texts).filter((t) => !p.show || p.show[t.key] !== false);
  const box = React.useRef<HTMLDivElement>(null);
  // 휴대폰처럼 탭을 옆으로 밀어 보는 화면에서 선택한 탭이 가려져 있으면 보이게(페이지는 위아래로 움직이지 않음)
  const menu = !!(p.overflow && !p.wrap);
  React.useEffect(() => {
    if (menu) return; // '…' 메뉴 탭은 Fluent가 선택 탭을 줄 안으로 옮김
    const root = box.current && (box.current.querySelector('.ms-Pivot') as HTMLElement | null);
    const on = root && (root.querySelector('.ms-Pivot-link.is-selected') as HTMLElement | null);
    if (!root || !on || root.scrollWidth <= root.clientWidth) return;
    const r = root.getBoundingClientRect();
    const t = on.getBoundingClientRect();
    // 오른쪽 끝 흐린 자리(12%)에 걸쳐도 옮김
    if (t.left < r.left || t.right > r.right - r.width * 0.12) root.scrollLeft = Math.max(0, root.scrollLeft + (t.left - r.left) - 24);
  }, [p.selected, menu]);
  // 오른쪽 흐림은 '더 있음' 표시: 끝까지 밀었거나 다 보이면 뺀다
  const [end, setEnd] = React.useState(false);
  React.useEffect(() => {
    const root = box.current && (box.current.querySelector('.ms-Pivot') as HTMLElement | null);
    if (menu || p.wrap || !root) return undefined;
    const check = (): void => setEnd(root.scrollLeft + root.clientWidth >= root.scrollWidth - 2);
    check();
    root.addEventListener('scroll', check);
    window.addEventListener('resize', check);
    return () => {
      root.removeEventListener('scroll', check);
      window.removeEventListener('resize', check);
    };
  });
  return (
    <div ref={box}>
      <Pivot
        selectedKey={p.selected}
        onLinkClick={(i) => i && p.onSelect(String(i.props.itemKey))}
        headersOnly={p.headersOnly}
        overflowAriaLabel="탭 더 보기"
        overflowBehavior={p.overflow && !p.wrap ? 'menu' : undefined}
        styles={p.wrap ? { root: { display: 'flex', flexWrap: 'wrap', whiteSpace: 'normal' } } : undefined}
        className={menu ? styles.pivotMenu : p.wrap ? styles.pivotWrap : end ? styles.pivotEnd : undefined}
      >
        {tabs.map((t) => (
          <PivotItem
            key={t.key}
            itemKey={t.key}
            headerText={`${t.name}${(p.suffix && p.suffix[t.key]) || ''}`}
            itemIcon={p.icons && p.icons[t.key]}
            itemCount={p.counts && p.counts[t.key]}
          />
        ))}
      </Pivot>
    </div>
  );
}

/** 기능 화면 제목(관리자가 바꾼 이름이 있으면 그것) */
export function FeatureTitle({ feature, icon, name }: { feature: string; icon: string; name: string }): React.ReactElement {
  const ctx = React.useContext(GuideContext);
  const url = ctx.link ? ctx.link(feature) : undefined;
  const [copied, setCopied] = React.useState<'ok' | 'fail' | undefined>();
  const copy = (): void => {
    if (!url) return;
    const done = (r: 'ok' | 'fail'): void => {
      setCopied(r);
      window.setTimeout(() => setCopied(undefined), 2500);
    };
    const fallback = (): void => {
      // Teams 안 등 clipboard가 막힌 곳
      try {
        const t = document.createElement('textarea');
        t.value = url;
        t.style.position = 'fixed';
        t.style.opacity = '0';
        document.body.appendChild(t);
        t.select();
        const ok = document.execCommand('copy');
        document.body.removeChild(t);
        done(ok ? 'ok' : 'fail');
      } catch {
        done('fail');
      }
    };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(url).then(() => done('ok'), fallback);
    else fallback();
  };
  return (
    <h2 className={`${styles.sectionTitle} ${styles.featureTitle}`} style={ctx.color && ctx.color(feature) ? tileVars(ctx.color(feature)!) : undefined}>
      <span className={styles.featureIcon} aria-hidden="true">
        {icon}
      </span>
      <span>{featureName(feature, name, ctx.texts)}</span>
      {url && (
        <button type="button" className={styles.dutyBtn} style={{ fontSize: 12, fontWeight: 400 }} title="이 기능으로 바로 들어오는 링크를 복사합니다(채팅·공지에 붙여 넣기)" onClick={copy}>
          {copied === 'ok' ? '✓ 복사됨' : copied === 'fail' ? '복사하지 못함' : '🔗 링크 복사'}
        </button>
      )}
      {copied === 'fail' && url && <input readOnly value={url} onFocus={(e) => e.target.select()} style={{ fontSize: 12, width: 280 }} aria-label="기능 링크" />}
    </h2>
  );
}

/** 기능 화면 맨 위 소개 글(비어 있으면 안 보임) */
export function FeatureIntro({ feature }: { feature: string }): React.ReactElement | null {
  const ctx = React.useContext(GuideContext);
  const text = featureIntro(feature, ctx.texts);
  if (!text.trim()) return null;
  return (
    <p className={styles.muted} style={{ marginTop: 2 }}>
      <Rich text={text} />
    </p>
  );
}
