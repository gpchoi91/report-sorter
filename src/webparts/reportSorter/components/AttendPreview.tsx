import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { DOC_NAME, IAttend, SICK_HOWS, SICK_PROOFS, docOf, whatObj } from '../services/attend';
import { attendPages, periodTexts, schoolYearOf } from '../services/attendDocs';
import type { ISealImage } from '../services/hwpxSeal';

const WHATS = ['결석', '지각', '조퇴', '결과'];
const F = ({ children }: { children: React.ReactNode }): React.ReactElement => <b className={styles.docFill}>{children}</b>;
/** 표시한 칸은 파란 ☑, 아니면 □ */
const Box = ({ on, children }: { on: boolean; children: React.ReactNode }): React.ReactElement => (
  <span className={styles.docBox}>
    {on ? <F>☑</F> : '□'} {children}
  </span>
);
/** 채운 줄만 파랗게(고르지 않은 줄은 양식 그대로) */
const Period = ({ l, what }: { l: IAttend[]; what: string }): React.ReactElement => (
  <>
    {periodTexts(l)[what].map((t, i) => (
      <div key={i}>{l.some((a) => a.what === what) ? <F>{t}</F> : <span className={styles.docBlank}>{t}</span>}</div>
    ))}
  </>
);
const day = (d: string, blank: string): string => (d ? `${Number(d.slice(0, 4))}년 ${Number(d.slice(5, 7))}월 ${Number(d.slice(8, 10))}일` : blank);

/** 채워질 서류를 가볍게 그린 미리 보기. 한 장에 다 들어가지 않으면 나뉘는 장마다 그린다(실제 파일은 학교 양식 그대로). 파란 글자 = 앱이 채움, 노란 칸 = 비워 두는 자리 */
interface IPreview {
  list: IAttend[];
  grade: number;
  cls: number;
  num?: number;
  teacher: string;
  seal?: ISealImage;
}
export function AttendPreview(p: IPreview): React.ReactElement {
  const pages = attendPages(p.list);
  return (
    <>
      {pages.length > 1 && (
        <p className={styles.attHint} style={{ margin: '0 0 8px' }}>
          한 장에 다 들어가지 않아 같은 신고서 <b>{pages.length}장</b>으로 나뉩니다. 파일은 하나입니다.
        </p>
      )}
      {pages.map((l, i) => (
        <Page key={i} {...p} list={l} />
      ))}
    </>
  );
}

function Page({ list, grade, cls, num, teacher, seal }: IPreview): React.ReactElement | null {
  const a = list[0];
  const on = (w: string): boolean => list.some((x) => x.what === w);
  const doc = docOf(a.code);
  if (!doc) return null;
  const sick = doc === 'sick';
  const stamp = seal ? (
    <span className={styles.docStamp}>
      (인)
      <img src={`data:image/png;base64,${seal.png}`} alt="내 직인" />
    </span>
  ) : (
    <mark className={styles.docWait}>(인)</mark>
  );
  return (
    <div className={styles.doc} aria-label={`${DOC_NAME[doc]} 미리 보기`} role="img">
      <div className={styles.docYear}>{schoolYearOf(a.from)}서식</div>
      <div className={styles.docTitle}>
        {a.code} (
        {WHATS.map((w) => (
          <span key={w}>
            {on(w) ? <F>☑</F> : '□'}
            {w}{' '}
          </span>
        ))}
        ) 신고서
      </div>
      <div className={styles.docHead}>
        <table>
          <tbody>
            <tr>
              <td rowSpan={2}>결재</td>
              <td>계</td>
              <td>교무</td>
              <td>교감</td>
              <td>교장</td>
            </tr>
            <tr>
              {sick ? (
                <>
                  <td /><td /><td />
                  <td>교감 전결</td>
                </>
              ) : (
                <>
                  <td>전</td><td>자</td><td>결</td><td>재</td>
                </>
              )}
            </tr>
          </tbody>
        </table>
        <table>
          <tbody>
            <tr>
              <td rowSpan={2}>대상자 인적사항</td>
              <td>
                제 <F>{grade}</F> 학년 <F>{cls}</F> 반 <F>{num || ''}</F> 번
              </td>
            </tr>
            <tr>
              <td className={styles.docLeft}>
                성명 : <F>{a.name}</F>
              </td>
            </tr>
          </tbody>
        </table>
      </div>
      {sick && (
        <p>
          본인은 다음과 같이 <F>{whatObj(list)}</F> 하였기에 보호자 연서로 신고합니다.
        </p>
      )}
      <table>
        <tbody>
          {WHATS.map((w, i) => (
            <tr key={w}>
              {i === 0 && <th rowSpan={4}>{sick ? '기  간' : '인정 기간'}</th>}
              <td className={styles.docKind}>
                {on(w) ? <F>☑</F> : '□'} {w}
              </td>
              <td className={styles.docLeft}>
                <Period l={list} what={w} />
              </td>
            </tr>
          ))}
          <tr>
            <th>사  유</th>
            <td colSpan={2} className={styles.docLeft}>
              <F>{a.reason}</F>
            </td>
          </tr>
          <tr>
            <th>{sick ? '첨부 서류' : '증빙 서류'}</th>
            <td colSpan={2} className={styles.docLeft}>
              {sick ? (
                SICK_PROOFS.map((x) => (
                  <Box key={x.key} on={a.proofs.indexOf(x.key) >= 0}>
                    {x.form}
                    {x.key === '기타' && <>({a.proofs.indexOf('기타') >= 0 && a.proofText ? <F>{a.proofText}</F> : '      '})</>}
                  </Box>
                ))
              ) : (
                <F>{a.proofText}</F>
              )}
            </td>
          </tr>
          {sick && (
            <>
              <tr>
                <th rowSpan={3}>담임교사 확인</th>
                <td>확인 일시</td>
                <td className={styles.docLeft}>{a.seen ? <F>{day(a.seen, '')}</F> : <span className={styles.docBlank}>{a.from.slice(0, 4)}년    월    일</span>}</td>
              </tr>
              <tr>
                <td>확인 방법</td>
                <td className={styles.docLeft}>
                  {SICK_HOWS.map((x) => (
                    <Box key={x.key} on={a.hows.indexOf(x.key) >= 0}>
                      {x.form}
                      {x.key === '기타' && <>({a.hows.indexOf('기타') >= 0 && a.howText ? <F>{a.howText}</F> : '      '})</>}
                    </Box>
                  ))}
                </td>
              </tr>
              <tr>
                <td colSpan={2}>
                  위와 같이 확인하였습니다. 담임교사 <F>{teacher}</F> {stamp}
                </td>
              </tr>
            </>
          )}
        </tbody>
      </table>
      <p className={styles.docMid}>
        <F>{day(a.wrote || list[list.length - 1].to, '')}</F>
      </p>
      {sick ? (
        <p className={styles.docRight}>
          학 생 : <F>{a.name}</F> <mark className={styles.docWait}>(인)</mark>
          <br />
          보호자 : <mark className={styles.docWait}>            (인)</mark>
        </p>
      ) : (
        <p className={styles.docMid}>
          담임 : <F>{teacher}</F> {stamp}
        </p>
      )}
      <p className={styles.docTo}>대진고등학교장 귀하</p>
    </div>
  );
}
