import * as React from 'react';
import { ComboBox, IComboBox, IComboBoxProps } from '@fluentui/react';

/**
 * 앱에서 쓰는 ComboBox(이름 고르기 등)는 모두 이것으로 쓴다.
 * Fluent ComboBox는 기본으로 펼친 목록 폭을 따로 재는데, 대화상자 안이나 좁은 칸에서는
 * 목록이 화면 끝에 아주 좁게 열려 이름이 '강...'처럼 잘린다. 그래서 늘
 *  - 목록 폭 = 입력 칸 폭(useComboBoxAsMenuWidth), 그보다 좁아지지 않게(min 200px)
 *  - 글이 길면 줄을 바꿔 다 보이게(잘라서 … 하지 않음)
 *  - 목록 높이는 360px까지(넘치면 스크롤)
 * 로 연다. (services/uiRules.test.ts가 Fluent ComboBox를 바로 쓰는 곳이 없는지 확인한다)
 */
export function AppComboBox(props: IComboBoxProps & { openOnType?: boolean }): React.ReactElement {
  const { openOnType, ...rest } = props;
  const s = (props.styles || {}) as Record<string, unknown>;
  const ref = React.useRef<IComboBox>(null);
  // Fluent ComboBox는 글자를 적어도 목록을 펼치지 않는다. openOnType이면 적는 대로 목록을 펼친다
  const typed = openOnType
    ? (t: string): void => {
        if (props.onInputValueChange) props.onInputValueChange(t);
        if (t && ref.current) ref.current.focus(true);
      }
    : props.onInputValueChange;
  return (
    <ComboBox
      useComboBoxAsMenuWidth
      dropdownMaxWidth={480}
      {...rest}
      componentRef={openOnType ? ref : props.componentRef}
      onInputValueChange={typed}
      calloutProps={{ calloutMinWidth: 200, ...(props.calloutProps || {}) }}
      comboBoxOptionStyles={{
        optionText: { whiteSpace: 'normal', overflow: 'visible', textOverflow: 'clip', wordBreak: 'keep-all' },
        root: { minHeight: 32, height: 'auto' },
        ...((props.comboBoxOptionStyles as object) || {})
      }}
      styles={{ ...s, optionsContainerWrapper: { maxHeight: 360, ...((s.optionsContainerWrapper as object) || {}) } }}
    />
  );
}
