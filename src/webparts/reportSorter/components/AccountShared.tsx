import * as React from 'react';
import { DefaultButton, IButtonStyles, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';

/**
 * 선생님 계정(M365)·학생 계정(M365) 화면이 함께 쓰는 모양(1.86.0).
 * 순서: 설명(AcctIntro) → 1. 양식 받기(TemplateBar) → 2. 고쳐서 올리기(DropZone) → 3. 미리 보기 확인 → 4. 바꾸기 → 바꾼 기록(StepTitle, 번호 없음).
 * 학생 화면(1.88.1)은 3. 학교 계정 읽기·5. 라이선스·비밀번호가 더 있고, 단계 안 작은 제목은 SubTitle.
 * 학생 화면처럼 단계가 더 있으면 번호를 이어 붙이고, 그 화면에만 있는 것(한 명 먼저 등)은 그 화면에 둔다.
 */

/** 맨 위 설명: 한 줄 소개 + 순서 */
export function AcctIntro(p: { what: React.ReactNode; steps: string[]; children?: React.ReactNode }): React.ReactElement {
  const marks = ['①', '②', '③', '④', '⑤', '⑥'];
  return (
    <div className={styles.muted} style={{ marginTop: 0, marginBottom: 8, wordBreak: 'keep-all', lineHeight: 1.55 }}>
      <div>{p.what}</div>
      <div>
        순서: {p.steps.map((s, i) => `${marks[i] || `${i + 1}.`} ${s}`).join(' → ')}
      </div>
      {p.children}
    </div>
  );
}

const SMALL: IButtonStyles = { root: { minWidth: 0, padding: '0 10px', height: 28 }, label: { whiteSpace: 'nowrap', fontWeight: 400 } };

/** 📥 양식 받기: [빈 양식] [지금 값을 채운 양식] + 아래 한 줄 설명 */
export function TemplateBar(p: {
  onBlank: () => void;
  onFilled: () => void;
  /** 지금 값을 채운 양식 단추 글자(기본 '지금 값을 채운 양식') */
  filledText?: string;
  busy?: string | boolean;
  /** 만드는 중 글자(기본 '만드는 중…') */
  busyText?: string;
  disabled?: boolean;
  filledDisabled?: boolean;
  /** 단추 줄 앞에 붙는 것(예: 학년도 고르기) */
  lead?: React.ReactNode;
  /** 단추 줄 끝에 붙는 것 */
  extra?: React.ReactNode;
  note?: React.ReactNode;
}): React.ReactElement {
  return (
    <div style={{ marginBottom: 8 }}>
      <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, alignItems: 'center' }}>
        {p.lead}
        <span aria-hidden="true">📥</span>
        <DefaultButton text="빈 양식" disabled={!!p.busy || p.disabled} onClick={p.onBlank} styles={SMALL} />
        <DefaultButton text={p.filledText || '지금 값을 채운 양식'} disabled={!!p.busy || p.disabled || p.filledDisabled} onClick={p.onFilled} styles={SMALL} />
        {p.extra}
        {p.busy && <Spinner size={SpinnerSize.xSmall} label={p.busyText || '만드는 중…'} labelPosition="right" />}
      </div>
      {p.note && (
        <div className={styles.muted} style={{ marginTop: 4, wordBreak: 'keep-all' }}>
          {p.note}
        </div>
      )}
    </div>
  );
}

/** 단계 제목(1. 엑셀 올리기 / 2. 미리 보기 확인 / 바꾼 기록) */
export function StepTitle(p: { n?: number; children: React.ReactNode; right?: React.ReactNode }): React.ReactElement {
  return (
    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center', marginTop: 16, marginBottom: 6 }}>
      <h3 style={{ margin: 0, fontSize: 15, wordBreak: 'keep-all' }}>
        {p.n ? `${p.n}. ` : ''}
        {p.children}
      </h3>
      {p.right}
    </div>
  );
}

/** 단계 안 작은 제목(반 그룹 / 학생 / 결과) */
export function SubTitle(p: { children: React.ReactNode; right?: React.ReactNode }): React.ReactElement {
  return (
    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center', marginTop: 12, marginBottom: 4 }}>
      <h4 style={{ margin: 0, fontSize: 14, wordBreak: 'keep-all' }}>{p.children}</h4>
      {p.right}
    </div>
  );
}

/** 엑셀 끌어 놓기 칸(누르면 파일 고르기) */
export function DropZone(p: {
  icon: string;
  title: string;
  hint: string;
  label: string;
  disabled?: boolean;
  onFile?: (f: File) => void;
  children?: React.ReactNode;
  /** 받는 파일(기본 .xlsx,.xlsm) */
  accept?: string;
  /** 여러 파일을 놓았을 때(주면 받지 않고 이것만 부름, 없으면 첫 파일) */
  onMany?: (n: number) => void;
  /** 주면 여러 파일을 한 번에 받는다(이때 onFile·onMany는 쓰지 않음) */
  onFiles?: (fs: File[]) => void;
}): React.ReactElement {
  const [over, setOver] = React.useState(false);
  const ref = React.useRef<HTMLInputElement>(null);
  const pick = (): void => {
    if (!p.disabled) ref.current?.click();
  };
  return (
    <>
      <div
        className={`${styles.drop} ${over ? styles.active : ''}`}
        role="button"
        tabIndex={0}
        aria-label={p.label}
        aria-disabled={p.disabled || undefined}
        style={p.disabled ? { opacity: 0.6, cursor: 'default' } : undefined}
        onClick={pick}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            pick();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          e.dataTransfer.dropEffect = p.disabled ? 'none' : 'copy';
          if (!p.disabled && !over) setOver(true);
        }}
        onDragLeave={(e) => {
          // 안쪽 글자 위로 옮길 때는 끄지 않는다
          if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setOver(false);
        }}
        onDrop={(e) => {
          e.preventDefault();
          setOver(false);
          if (p.disabled) return;
          const fs = e.dataTransfer.files;
          if (!fs || !fs.length) return;
          if (p.onFiles) return p.onFiles(Array.from(fs));
          if (fs.length > 1 && p.onMany) return p.onMany(fs.length);
          if (p.onFile) p.onFile(fs[0]);
        }}
      >
        <div className={styles.dropIcon}>{over ? '📥' : p.icon}</div>
        <div style={{ wordBreak: 'keep-all' }}>
          <b>{p.title}</b>
        </div>
        <div className={styles.muted} style={{ wordBreak: 'keep-all' }}>
          {p.hint}
        </div>
        {p.children}
      </div>
      <input
        ref={ref}
        type="file"
        accept={p.accept || '.xlsx,.xlsm'}
        multiple={!!p.onFiles || undefined}
        aria-label={p.label}
        tabIndex={-1}
        style={{ display: 'none' }}
        onChange={(e) => {
          const fs = Array.from(e.target.files || []);
          e.target.value = '';
          if (fs.length && p.onFiles) p.onFiles(fs);
          else if (fs[0] && p.onFile) p.onFile(fs[0]);
        }}
      />
    </>
  );
}

/** ▶ 접는 안내. items를 주면 글머리표 목록으로 */
export function More(p: { title: string; children?: React.ReactNode; items?: React.ReactNode[] }): React.ReactElement {
  return (
    <details style={{ marginBottom: 6 }}>
      <summary style={{ cursor: 'pointer', wordBreak: 'keep-all', padding: '4px 0' }}>{p.title}</summary>
      <div className={styles.muted} style={{ margin: '4px 0 0 16px', wordBreak: 'keep-all', lineHeight: 1.55 }}>
        {p.items && (
          <ul style={{ margin: 0, paddingLeft: 18 }}>
            {p.items.map((x, i) => (
              <li key={i}>{x}</li>
            ))}
          </ul>
        )}
        {p.children}
      </div>
    </details>
  );
}

/** 단추·안내 한 줄(줄바꿈 되는 가로 줄) */
export function ActionRow(p: { children: React.ReactNode; style?: React.CSSProperties }): React.ReactElement {
  return <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center', ...p.style }}>{p.children}</div>;
}

/** 양식 받기 옆 '어느 그룹' 고르기(1.94): 고르면 그 그룹 사람만 지금 값을 채운 양식에 넣음. 목록은 처음 펼칠 때 읽음 */
export function TemplateGroupPick(p: {
  groups?: { id: string; displayName: string; mail?: string | null }[];
  loading?: boolean;
  error?: string;
  value: string;
  disabled?: boolean;
  onOpen: () => void;
  onChange: (id: string) => void;
}): React.ReactElement {
  const opts = [{ key: '', text: '전체' }].concat(
    (p.groups || [])
      .slice()
      .sort((a, b) => a.displayName.localeCompare(b.displayName, 'ko'))
      .map((g) => ({ key: g.id, text: g.mail ? `${g.displayName} (${g.mail})` : g.displayName }))
  );
  // 고른 그룹이 목록을 읽기 전이라도 보이게
  return (
    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', flex: '1 1 100%', minWidth: 0 }}>
      <span className={styles.muted} style={{ fontSize: 13 }}>
        지금 값 채울 그룹
      </span>
      <AppComboBox
        ariaLabel="지금 값을 채울 그룹"
        options={opts}
        selectedKey={p.value}
        allowFreeform={false}
        autoComplete="on"
        openOnType
        disabled={p.disabled}
        placeholder={p.loading ? '그룹 목록을 읽는 중…' : '전체'}
        onMenuOpen={p.onOpen}
        onFocus={p.onOpen}
        onChange={(_, o) => p.onChange(o ? String(o.key) : '')}
        styles={{ root: { width: '100%', maxWidth: 480, minWidth: 200 }, container: { flex: '1 1 220px' } }}
      />
      {p.value && (p.groups || []).some((g) => g.id === p.value) && (
        <span className={styles.muted} style={{ flex: '1 1 100%', wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
          고른 그룹: {((p.groups || []).find((g) => g.id === p.value) || { displayName: '' }).displayName}
        </span>
      )}
      {p.loading && <Spinner size={SpinnerSize.xSmall} label="그룹을 읽는 중…" labelPosition="right" />}
      {p.error && (
        <span className={styles.badText}>
          {p.error} <DefaultButton text="다시 시도" onClick={p.onOpen} styles={SMALL} />
        </span>
      )}
    </span>
  );
}
