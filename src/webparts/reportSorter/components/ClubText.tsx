import * as React from 'react';
import { IClubRow } from '../services/myClass';
import { clubHover, clubTeacherNames } from '../services/clubView';

/** '동아리(선생님)' 글. 좁은 칸에서는 괄호 앞에서 줄이 바뀐다 */
export function ClubText({ clubs }: { clubs: IClubRow[] }): React.ReactElement {
  return (
    <span title={clubHover(clubs)}>
      {clubs.map((c, i) => {
        const t = clubTeacherNames(c);
        return (
          <React.Fragment key={`${c.club}|${i}`}>
            {i > 0 && ', '}
            {c.club}
            {t && (
              <>
                <wbr />({t})
              </>
            )}
          </React.Fragment>
        );
      })}
    </span>
  );
}

/** 계정 글. 좁은 칸에서는 @ 앞에서 줄이 바뀐다 */
export function AccountText({ v }: { v: string }): React.ReactElement {
  const at = v.indexOf('@');
  if (at <= 0) return <>{v}</>;
  return (
    <>
      {v.slice(0, at)}
      <wbr />
      {v.slice(at)}
    </>
  );
}
