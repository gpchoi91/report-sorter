import * as React from 'react';
import { ISchoolAccounts } from '../services/names';

/**
 * 앱 시작 때 한 번 읽은 학교 계정 목록(ReportSorter가 채움). 권한 판정(permissionWho·managerWho)마다 같은 목록을 쓴다.
 * undefined = 처음 화면 밖에서 쓰는 경우(예전처럼 앱이 아는 자료로만 판정)
 */
export const SchoolAccountsContext = React.createContext<ISchoolAccounts | undefined>(undefined);

export function useSchoolAccounts(): ISchoolAccounts | undefined {
  return React.useContext(SchoolAccountsContext);
}
