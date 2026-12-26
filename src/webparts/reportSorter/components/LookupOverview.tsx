import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { PagedRows } from './Pager';
import { COMMON_BLOCK, ICourse, ITimetable, blockOrder, splitTeachers, teacherText } from '../services/timetable';
import { blockSummary, blocksOf, classBlockMatrix, classSpread, courseGrid, electives, subjectSummary } from '../services/courseStats';
import { loadExcelJS } from '../services/dutyBook';
import { XLSX_TYPE, safeFileName, saveBlob } from '../services/download';
import { BlockBadge, GRADES, Segment } from './LookupView';

/** 수업·분반 조회 2단계: 한눈에 보기 · 이동반 편성표 · 분반 현황 */

interface IProps {
  tt: ITimetable;
  grade: number;
  setGrade: (g: number) => void;
  openCourse: (c: ICourse) => void;
  openClass: (grade: number, cls: number) => void;
}

const blockName = (b: string): string => (b === COMMON_BLOCK ? '공통' : `${b}블록`);
const yearTitle = (tt: ITimetable): string => `${tt.year ? `${tt.year}학년도 ` : ''}${tt.semester ? `${tt.semester}학기 ` : ''}`;

function Empty({ grade }: { grade: number }): React.ReactElement {
  return (
    <div className={styles.empty}>
      <div className={styles.emptyIcon}>📭</div>
      <p>{grade}학년에는 선택(이동) 수업이 없습니다.</p>
    </div>
  );
}

// ---------------------------------------------------------------- 한눈에 보기

export function OverviewTab(p: IProps): React.ReactElement {
  const { tt, grade } = p;
  const list = electives(tt, grade);
  const students = tt.students.filter((s) => s.grade === grade);
  const classes = students.map((s) => s.cls).filter((v, i, a) => a.indexOf(v) === i);
  const teachers = list
    .reduce((a: string[], c) => a.concat(splitTeachers(c.teacher)), [])
    .filter((t, i, a) => !!t && a.indexOf(t) === i);
  const blocks = blockSummary(list);
  const subjects = subjectSummary(list);
  const m = classBlockMatrix(tt, grade);
  // 칸 색: 가장 적은 칸 ~ 가장 많은 칸 사이에서 진하기
  const counts = ([] as number[]).concat(...m.classes.map((c) => m.blocks.map((b) => m.cell(c, b).courses))).filter((n) => n > 0);
  const lo = counts.length ? Math.min(...counts) : 0;
  const hi = counts.length ? Math.max(...counts) : 1;

  return (
    <>
      <div className={styles.filterRow}>
        <Segment items={GRADES} value={grade} onChange={p.setGrade} />
      </div>
      <div className={styles.stats}>
        {[
          ['🧑‍🎓', `${students.length}명`, '학생'],
          ['🏫', `${classes.length}개`, '반'],
          ['📚', `${list.length}개`, '선택 수업'],
          ['🧩', `${blocks.length}개`, '블록'],
          ['👩‍🏫', `${teachers.length}명`, '선택 수업 선생님']
        ].map(([icon, v, label]) => (
          <div key={label} className={styles.stat}>
            <span className={styles.statIcon}>{icon}</span>
            <div>
              <div className={styles.statValue}>{v}</div>
              <div className={styles.muted}>{label}</div>
            </div>
          </div>
        ))}
      </div>
      {!list.length ? (
        <Empty grade={grade} />
      ) : (
        <>
          <h3 className={styles.h3}>블록별</h3>
          <div className={styles.tableWrap}>
            <table className={styles.table} style={{ width: 'auto', minWidth: 520 }}>
              <thead>
                <tr>
                  <th>블록</th>
                  <th>수업</th>
                  <th>듣는 학생</th>
                  <th>한 수업 평균</th>
                  <th>가장 적은 수업</th>
                  <th>가장 많은 수업</th>
                </tr>
              </thead>
              <tbody>
                {blocks.map((b) => (
                  <tr key={b.block}>
                    <td>
                      <BlockBadge block={b.block} />
                    </td>
                    <td>{b.courses}개</td>
                    <td>{b.students}명</td>
                    <td>{b.avg}명</td>
                    <td>{b.min}명</td>
                    <td>{b.max}명</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <h3 className={styles.h3}>과목별 (학생 많은 순)</h3>
          <div className={styles.tableWrap}>
            <table className={styles.table} style={{ width: 'auto', minWidth: 560 }}>
              <thead>
                <tr>
                  <th>과목</th>
                  <th>블록</th>
                  <th>분반</th>
                  <th>학생</th>
                  <th>선생님</th>
                </tr>
              </thead>
              <tbody>
                {subjects.map((s) => (
                  <tr key={s.subject}>
                    <td>
                      <b>{s.subject}</b>
                    </td>
                    <td>
                      {s.blocks.map((b) => (
                        <BlockBadge key={b} block={b} />
                      ))}
                    </td>
                    <td>{s.sections}개</td>
                    <td>{s.students}명</td>
                    <td>{s.teachers.join(', ') || <span className={styles.muted}>(미입력)</span>}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <h3 className={styles.h3}>반 × 블록: 그 반 학생들이 흩어지는 수업 수</h3>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            칸의 숫자는 그 반 학생들이 그 블록에서 듣는 서로 다른 수업 수입니다. 진할수록 많이 흩어집니다. 누르면 반별 조회로 갑니다.
          </p>
          <div className={styles.tableWrap}>
            <table className={styles.ttGrid} style={{ minWidth: 0 }}>
              <thead>
                <tr>
                  <th>반</th>
                  {m.blocks.map((b) => (
                    <th key={b}>{blockName(b)}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {m.classes.map((cls) => (
                  <tr key={cls}>
                    <th>{cls}반</th>
                    {m.blocks.map((b) => {
                      const x = m.cell(cls, b);
                      const a = hi > lo ? (x.courses - lo) / (hi - lo) : 0.5;
                      return (
                        <td
                          key={b}
                          className={styles.heatCell}
                          style={{ background: x.courses ? `rgba(91, 95, 199, ${0.1 + a * 0.5})` : undefined, minWidth: 64, padding: '6px 4px' }}
                          onClick={() => p.openClass(grade, cls)}
                          title={`${grade}학년 ${cls}반 ${blockName(b)}: 수업 ${x.courses}개, 학생 ${x.students}명`}
                        >
                          {x.courses || '-'}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </>
  );
}

// ---------------------------------------------------------------- 이동반 편성표

export function GridTab(p: IProps): React.ReactElement {
  const { tt, grade } = p;
  const list = electives(tt, grade);
  const g = courseGrid(list);

  const download = async (): Promise<void> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(`${grade}학년 편성표`);
    const title = `${yearTitle(tt)}${grade}학년 이동반 편성표`;
    ws.addRow([title]);
    ws.mergeCells(1, 1, 1, g.sections.length + 1);
    ws.getRow(1).font = { bold: true, size: 14 };
    ws.addRow(['블록', ...g.sections.map((s) => `${s}반`)]);
    ws.getRow(2).font = { bold: true };
    for (const b of g.blocks) {
      const row = ws.addRow([
        blockName(b),
        ...g.sections.map((s) =>
          g
            .cell(b, s)
            .map((c) => `${c.short}\n${c.teacher}${c.room ? ` · ${c.room}` : ''}\n${c.students.length}명`)
            .join('\n\n')
        )
      ]);
      row.alignment = { wrapText: true, vertical: 'top' };
    }
    ws.getColumn(1).width = 10;
    for (let i = 0; i < g.sections.length; i++) ws.getColumn(i + 2).width = 18;
    ws.eachRow((row, n) => {
      if (n < 2) return;
      row.eachCell((cell) => {
        cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
      });
    });
    ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 };
    saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), `${safeFileName(title)}.xlsx`);
  };

  return (
    <>
      <div className={styles.filterRow}>
        <Segment items={GRADES} value={grade} onChange={p.setGrade} />
        <button type="button" className={styles.pillBtn} onClick={download} disabled={!list.length}>
          📥 편성표 엑셀
        </button>
      </div>
      {!list.length ? (
        <Empty grade={grade} />
      ) : (
        <div className={styles.tableWrap}>
          <table className={styles.ttGrid}>
            <thead>
              <tr>
                <th>블록</th>
                {g.sections.map((s) => (
                  <th key={s}>{s}반</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {g.blocks.map((b) => (
                <tr key={b}>
                  <th>
                    <BlockBadge block={b} />
                  </th>
                  {g.sections.map((s) => (
                    <td key={s}>
                      {g.cell(b, s).map((c) => (
                        <button key={c.key} type="button" className={styles.ttCell} onClick={() => p.openCourse(c)} title={`${c.subject} · ${c.room}`}>
                          <span className={styles.ttCount}>{c.students.length}</span>
                          <b>{c.short}</b>
                          {c.teacher || <span className={styles.muted}>{teacherText(c)}</span>}
                          <br />
                          <span className={styles.muted}>{c.room}</span>
                        </button>
                      ))}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {g.outside.length > 0 && (
        <div className={styles.ttOutside}>
          <b>편성표에 없는 수업 {g.outside.length}개</b>
          <span className={styles.muted}> · 수강 시트에만 있고 담당 수업에 없어 이동반 번호가 없습니다. 관리자에게 확인해 주세요.</span>
          <div className={styles.classMix}>
            {g.outside.map((c) => (
              <button key={c.key} type="button" className={styles.mixChip} onClick={() => p.openCourse(c)} title={`${c.subject} · ${c.room}`}>
                <BlockBadge block={c.block} /> {c.short} <b>{c.students.length}명</b>
              </button>
            ))}
          </div>
        </div>
      )}
      <p className={styles.muted}>
        칸을 누르면 그 수업의 분반 명단으로 갑니다. 오른쪽 위 숫자는 수강 학생 수입니다.
        <span className={styles.showSm}> 표가 넓으면 옆으로 밀어 보세요.</span>
      </p>
    </>
  );
}

// ---------------------------------------------------------------- 분반 현황

type Sort = 'order' | 'many' | 'few';

export function StatusTab(p: IProps): React.ReactElement {
  const { tt, grade } = p;
  const [block, setBlock] = React.useState('');
  const [sort, setSort] = React.useState<Sort>('order');
  const all = electives(tt, grade);
  const blocks = blocksOf(all);
  const avgOf: { [b: string]: number } = {};
  blockSummary(all).forEach((b) => (avgOf[b.block] = b.avg));
  let list = all.filter((c) => !block || c.block === block);
  if (sort === 'many') list = list.slice().sort((a, b) => b.students.length - a.students.length);
  if (sort === 'few') list = list.slice().sort((a, b) => a.students.length - b.students.length);
  /** 블록 평균의 절반 미만이거나 1.5배 넘으면 표시 */
  const tone = (c: ICourse): string => {
    const avg = avgOf[c.block] || 0;
    const n = c.students.length;
    if (avg && n < avg * 0.5) return styles.sizeLow;
    if (avg && n > avg * 1.5) return styles.sizeHigh;
    return '';
  };

  const download = async (): Promise<void> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(`${grade}학년 분반 현황`);
    const title = `${yearTitle(tt)}${grade}학년 분반 현황`;
    ws.addRow([title]);
    ws.mergeCells('A1:H1');
    ws.getRow(1).font = { bold: true, size: 14 };
    ws.addRow(['블록', '이동반', '과목', '선생님', '강의실', '인원', '블록 평균', '반별 학생 수']);
    ws.getRow(2).font = { bold: true };
    for (const c of all.slice().sort((a, b) => blockOrder(a.block) - blockOrder(b.block) || a.section - b.section))
      ws.addRow([
        blockName(c.block),
        c.section || '',
        c.subject,
        c.teacher,
        c.room,
        c.students.length,
        avgOf[c.block] || 0,
        classSpread(c)
          .map((x) => `${x.cls}반 ${x.n}`)
          .join(', ')
      ]);
    [10, 8, 18, 12, 18, 8, 10, 48].forEach((w, i) => (ws.getColumn(i + 1).width = w));
    ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: 8 } };
    ws.views = [{ state: 'frozen', ySplit: 2 }];
    saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), `${safeFileName(title)}.xlsx`);
  };

  return (
    <>
      <div className={styles.filterRow}>
        <Segment
          items={GRADES}
          value={grade}
          onChange={(g) => {
            p.setGrade(g);
            setBlock('');
          }}
        />
        <button type="button" className={styles.pillBtn} onClick={download} disabled={!all.length}>
          📥 분반 현황 엑셀
        </button>
      </div>
      {!all.length ? (
        <Empty grade={grade} />
      ) : (
        <>
          <div className={styles.filterRow}>
            {blocks.length > 1 && (
              <Segment items={[{ key: '', text: '전체 블록' }].concat(blocks.map((b) => ({ key: b, text: blockName(b) })))} value={block} onChange={setBlock} />
            )}
            <Segment
              items={[
                { key: 'order' as Sort, text: '편성순' },
                { key: 'many' as Sort, text: '인원 많은 순' },
                { key: 'few' as Sort, text: '인원 적은 순' }
              ]}
              value={sort}
              onChange={setSort}
            />
          </div>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            인원이 블록 평균의 절반보다 적으면 <span className={styles.sizeLow}>빨강</span>, 1.5배보다 많으면 <span className={styles.sizeHigh}>노랑</span>으로 표시합니다.
          </p>
          <PagedRows rows={list} label="분반 현황 쪽 번호" reset={`${grade}|${block}|${sort}`}>
            {(rows) => (
              <div className={styles.tableWrap}>
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>블록</th>
                      <th>반</th>
                      <th>과목</th>
                      <th>선생님</th>
                      <th>강의실</th>
                      <th>인원</th>
                      <th style={{ minWidth: 260 }}>반별 학생 수</th>
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map((c) => (
                      <tr key={c.key} className={styles.clickRows} onClick={() => p.openCourse(c)} style={{ cursor: 'pointer' }}>
                        <td>
                          <BlockBadge block={c.block} />
                        </td>
                        <td>{c.section || '—'}</td>
                        <td>
                          <b>{c.subject}</b>
                        </td>
                        <td>{c.teacher || <span className={styles.muted}>{teacherText(c)}</span>}</td>
                        <td className={styles.muted}>{c.room}</td>
                        <td className={tone(c)}>{c.students.length}명</td>
                        <td>
                          {classSpread(c).map((x) => (
                            // 꼬리표 사이의 빈칸에서 줄이 바뀐다(없으면 모든 꼬리표가 한 줄로 붙음)
                            <React.Fragment key={x.cls}>
                              <span className={styles.roleTag}>
                                {x.cls}반 {x.n}
                              </span>{' '}
                            </React.Fragment>
                          ))}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </PagedRows>
        </>
      )}
    </>
  );
}
