import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IStudent, toStudentId } from '../services/classify';
import { CERT_ACCEPT, CertPicks, ICertMatch, undecided } from '../services/volunteerCert';
import { AppComboBox } from './Combo';

/** 파일 올리는 칸(끌어 놓기·고르기). 글을 주지 않으면 확인서 */
export function CertDrop({ busy, disabled, onFiles, accept, icon, title, hint }: { busy?: string; disabled?: boolean; onFiles: (f: File[]) => void; accept?: string; icon?: string; title?: string; hint?: string }): React.ReactElement {
  const ref = React.useRef<HTMLInputElement>(null);
  const [over, setOver] = React.useState(false);
  const off = disabled || !!busy;
  return (
    <>
      <div
        className={`${styles.drop} ${over ? styles.active : ''}`}
        role="button"
        tabIndex={0}
        aria-disabled={off || undefined}
        onClick={() => !off && ref.current?.click()}
        onKeyDown={(e) => {
          if (off || (e.key !== 'Enter' && e.key !== ' ')) return;
          e.preventDefault();
          ref.current?.click();
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setOver(true);
        }}
        onDragLeave={() => setOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setOver(false);
          const f = Array.prototype.slice.call(e.dataTransfer.files) as File[];
          if (!off && f.length) onFiles(f);
        }}
      >
        {busy ? (
          <Spinner size={SpinnerSize.medium} label={busy} />
        ) : (
          <>
            <div className={styles.dropIcon}>{icon || '📄'}</div>
            <div>
              <b>{title || '봉사활동 확인서를 여기로 끌어 놓으세요'}</b>
            </div>
            <div className={styles.muted}>{hint || '또는 눌러서 고르기 · hwp, hwpx, PDF(스캔도 됨), 사진 · 확인서 하나가 여러 장이면 함께 골라 주세요'}</div>
          </>
        )}
      </div>
      <input
        ref={ref}
        type="file"
        accept={accept || CERT_ACCEPT}
        multiple
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = Array.prototype.slice.call(e.target.files || []) as File[];
          e.target.value = '';
          if (f.length) onFiles(f);
        }}
      />
    </>
  );
}

/** 확인서에서 읽은 명부: 학교 명단과 다른 줄만 선생님이 정한다 */
export function CertMatches(p: { list: ICertMatch[]; picks: CertPicks; roster: IStudent[]; onPick: (i: number, id: string | undefined) => void; disabled?: boolean }): React.ReactElement {
  const { list, picks, roster } = p;
  const [all, setAll] = React.useState(false);
  const left = undecided(list, picks);
  const ask = list.filter((m) => m.kind === 'ask').length;
  const rows = list.map((m, i) => ({ m, i })).filter((x) => all || x.m.kind !== 'ok');
  rows.sort((a, b) => (all ? 0 : (a.m.kind === 'ask' ? 0 : 1) - (b.m.kind === 'ask' ? 0 : 1)) || a.i - b.i);
  // 날짜·내용만 읽힘: '모두 맞습니다'로 보이지 않게
  const none = !list.length;
  const options = React.useMemo(() => roster.map((s) => ({ key: toStudentId(s), text: `${s.name} (${s.grade}-${s.cls} ${s.num}번)` })), [roster]);
  if (none) return <p className={styles.volNote}>확인서에서 학생을 읽지 못했습니다(또는 우리 반 학생이 없습니다). 아래 ‘학생’에서 직접 골라 주세요.</p>;
  return (
    <div>
      <div className={styles.volStats}>
        <div>
          <b>{list.length}명</b>읽은 학생
        </div>
        <div>
          <b>{list.length - ask}명</b>명단과 맞음
        </div>
        <div className={left ? styles.volWarnBox : undefined}>
          <b>{left}명</b>확인할 학생
        </div>
      </div>
      <div className={styles.segment} role="group" aria-label="볼 학생">
        <button type="button" aria-pressed={!all} className={!all ? styles.segOn : ''} onClick={() => setAll(false)}>
          확인할 학생만
        </button>
        <button type="button" aria-pressed={all} className={all ? styles.segOn : ''} onClick={() => setAll(true)}>
          모두 보기
        </button>
      </div>
      {!rows.length && <p className={styles.okText}>✓ 읽은 학생이 모두 학교 명단과 맞습니다.</p>}
      {rows.length > 0 && (
        <div className={styles.tableWrap} style={{ maxHeight: 460, overflowY: 'auto', marginTop: 8 }}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>확인서</th>
                <th>시간</th>
                <th>학교 명단과 맞춰 본 결과</th>
              </tr>
            </thead>
            <tbody>
              {rows.map(({ m, i }) => (
                <tr key={i} className={m.kind === 'ask' && picks[i] === undefined ? styles.volLook : undefined}>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    {m.p.g || '?'}-{m.p.cls || '?'} {m.p.num || '?'}번 {m.p.name || '(이름 못 읽음)'}
                  </td>
                  <td>{m.p.h !== undefined ? `${m.p.h}시간` : '빈칸'}</td>
                  <td>
                    {m.kind === 'ok' && <span className={styles.volTagOk}>✓ 명단과 같음</span>}
                    {m.kind === 'fix' && (
                      <>
                        <span className={styles.volTagOk}>✓ 맞춤</span> <span className={styles.muted}>{m.note}</span>
                      </>
                    )}
                    {m.kind === 'ask' && <Decide m={m} i={i} pick={picks[i]} options={options} onPick={p.onPick} disabled={p.disabled} />}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

function Decide({ m, i, pick, options, onPick, disabled }: { m: ICertMatch; i: number; pick: string | undefined; options: { key: string; text: string }[]; onPick: (i: number, id: string | undefined) => void; disabled?: boolean }): React.ReactElement {
  const [other, setOther] = React.useState(false);
  const cand = m.student && toStudentId(m.student);
  const nameOf = (id: string): string => (options.filter((o) => o.key === id)[0] || { text: id }).text;
  if (pick !== undefined)
    return (
      <>
        <span className={pick ? styles.volTagOk : styles.volTag}>{pick ? `✓ ${nameOf(pick)}` : '넣지 않음'}</span>{' '}
        <button type="button" className={styles.linkBtn} disabled={disabled} onClick={() => onPick(i, undefined)}>
          다시 정하기
        </button>
      </>
    );
  return (
    <div>
      <div>{m.note}</div>
      <div className={styles.volDecide}>
        {cand && !other && (
          <button type="button" className={styles.pillBtn} disabled={disabled} onClick={() => onPick(i, cand)}>
            {nameOf(cand)} 넣기
          </button>
        )}
        {!other && (
          <button type="button" className={styles.pillBtn} disabled={disabled} onClick={() => setOther(true)}>
            {cand ? '다른 학생 고르기' : '학생 고르기'}
          </button>
        )}
        {other && (
          <AppComboBox
            ariaLabel="학생 고르기"
            placeholder="이름을 적어 찾기"
            allowFreeform
            autoComplete="on"
            openOnType
            options={options}
            disabled={disabled}
            onChange={(_, o) => o && onPick(i, String(o.key))}
            styles={{ root: { width: 210 } }}
          />
        )}
        <button type="button" className={styles.pillBtn} disabled={disabled} onClick={() => onPick(i, '')}>
          넣지 않기
        </button>
      </div>
    </div>
  );
}
