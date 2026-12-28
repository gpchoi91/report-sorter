import { hasAsk, hiddenAt, maskForAi, peopleOf, sentText } from './caMask';
import { ICaDraft, emptyDraft, putStudents, setFrom } from './classAssign';

// 모두 지어낸 이름
const NAMES = ['류미르', '권솔길', '남궁하람', '이솔', '정모두', '박지원', '강이유'];
const draft = (names = NAMES): ICaDraft => setFrom(putStudents(emptyDraft(2027, 2), names.map((name, i) => ({ name, id: `1010${i + 1}`, sc: { 평균: 60 + i } })), ['평균']), 'g', { from: 1, to: 12 });
const PEOPLE = ['한노을', '문지원', '장가온', '조태양', 'Nguyen Van An', '김별', '나정도'];
const sent = (t: string, d = draft(), p = PEOPLE): string => sentText(maskForAi(t, d, p));
const PARTS = ['', '은', '는', '이', '가', '을', '를', '이랑', '랑', '하고', '과', '와', '도', '만', '의', '에게', '한테', '이는', '이가', '이를', '이도', '이랑은', '하고는', '보다', '처럼', '같은', '때문에', '말고', '빼고', '부터', '까지', '학생', '학생은', '군', '군이랑', '님', '씨', '이네', '입니다', '이에요', '예요', '이라서', '이고', '인데', '끼리'];

describe('AI에 보내기 전에 가리기: 이름이 새지 않는지', () => {
  it('이 배정의 학생은 토씨가 붙거나, 성을 빼거나, 글자를 띄어 써도 이름이 나가지 않는다', () => {
    const bad: string[] = [];
    [['류미르', '미르'], ['권솔길', '솔길'], ['남궁하람', '하람']].forEach(([full, given]) =>
      PARTS.forEach((x) =>
        [full, given, Array.from(full).join(' '), `${full.slice(0, -2)} ${given}`, `${full.slice(0, -2)}.${given}`, `${full}(10101)`, `1반 ${full}`, `1반${full}`].forEach((w) =>
          [`${w}${x} 3반으로 보내 주세요`, `꼭 ${w}${x} 따로 해 주세요`, `박지원, ${w}${x} 분리`].forEach((t) => sent(t).replace(/\s/g, '').indexOf(given) >= 0 && bad.push(t))
        )
      )
    );
    expect(bad).toEqual([]);
  });
  it('다른 학년 학생과 선생님도 마찬가지다', () => {
    const bad: string[] = [];
    ['한노을', '문지원', '장가온', '한 노을', '문 지 원'].forEach((w) => PARTS.forEach((x) => [`${w}${x} 3반으로`, `류미르랑 ${w}${x} 분리`, `어제 ${w}${x} 말씀하셨어요`].forEach((t) => /노을|지원|가온/.test(sent(t).replace(/\s/g, '')) && bad.push(t))));
    ['노을이랑', '가온이가', '노을쌤이', '가온 선생님이', '지원이랑', '지원이는'].forEach((w) => [`${w} 류미르 같이`, `류미르는 ${w} 같이`].forEach((t) => /노을|지원|가온/.test(sent(t)) && bad.push(t)));
    expect(bad).toEqual([]);
    expect(sent('Nguyen Van An이랑 류미르 분리')).not.toMatch(/Nguyen|Van|An/);
  });
  it('명단에 없어도 이름으로 보이는 말은 가려 두고, 담당자가 누르면 보낸다', () => {
    ['홍길동이랑', '홍길동은', '김민수입니다', '민준이랑', '서연이는', '이○○은', '김군이', '박모군과', '최쌤이', '차선생이', 'Minsu랑', '안 지훈이랑', '황보민준이'].forEach((w) => {
      const s = sent(`류미르는 ${w} 다른 반으로 해 주세요`);
      expect([w, s]).toEqual([w, '학생1는 (뺌) 다른 반으로 해 주세요']);
    });
    const m = maskForAi('류미르는 홍길동이랑 분리', draft());
    const at = m.lines[0].findIndex((t) => t.kind === 'maybe');
    expect(m.lines[0][at].t).toBe('홍길동이랑');
    expect(hiddenAt(m.lines[0][at], undefined)).toBe(true);
    expect(sentText(m, { [`0-${at}`]: false })).toBe('학생1는 홍길동이랑 분리');
  });
  it('이름이 보통 낱말과 같은 학생은 가려 두고 담당자가 고르게 한다', () => {
    expect(sent('모두랑 솔길이 분리')).toBe('(뺌) 학생1이 분리');
    expect(sent('이유랑 솔길이 분리')).not.toContain('이유');
    expect(sent('정모두랑 강이유 분리')).toBe('학생1랑 학생2 분리');
    // 그 이름의 학생이 없으면 보통 말이다
    expect(sent('모두 같은 반으로, 이유는 없어요', draft(['류미르', '권솔길']))).toBe('모두 같은 반으로, 이유는 없어요');
  });
  it('학번, 수험 번호, 전화번호, 점수, 등급, 반과 번호, 주소는 나가지 않는다', () => {
    ['20315', '010-1234-5678', '010 1234 5678', '01012345678', '2027-0123', '85.5점', '92점', '3등급', '전교 12등', '1-3-12', '3반 12번', 'abc@school.kr', 'https://a.kr/b'].forEach((x) => {
      const s = sent(`류미르 ${x} 2반으로`);
      expect([x, s]).toEqual([x, expect.not.stringMatching(/\d{3}|점|등급|12|abc|a\.kr|85|92/)]);
      expect(s).toContain('2반으로');
    });
  });
  it('반, 명, 순위, 날짜는 가고 점수와 등급, 번호로 쓴 숫자는 어떻게 적어도 나가지 않는다', () => {
    ['평균 85라서', '국어 90 수학 72', '(85)', '원점수 77', '내신 3이라', '등급이 3이라', '3 등급', '85 점', '전교 5 등', '석차 12', '상위 10%', 'A등급', '일등급', '백점', '80대 점수', '1~2등급', '88/100', '12번', '1/3/12'].forEach((x) =>
      expect([x, sent(`류미르 ${x} 옮겨 주세요`)]).toEqual([x, expect.not.stringMatching(/85|90|72|77|[^생]3|12|10|A|일등급|백점|80|[^생][1258]/)])
    );
    ['1,2반 말고', '1, 2반 말고', '3~5반 중에', '1반->5반으로', '1=>5반으로', '1ㆍ2반 말고', '3학년3반으로', '과중9반으로', '중3 때부터', '3월 2일부터', '4,1,2,3,5,6반 말고', '두 명을 1명씩', '2학기에'].forEach((x) =>
      expect([x, sent(`류미르는 ${x} 옮겨 주세요`)]).toEqual([x, `학생1는 ${x.replace('ㆍ', '·')} 옮겨 주세요`])
    );
  });
  it('피하라는 부탁은 그대로 가고, 피해를 입었다는 말만 빠진다', () => {
    ['3반만 피해 배정해 주세요', '3반을 피해 보내 주세요', '같은 반 피해 달라고 하심', '같은 반 피해 부탁드려요', '같은 반 피해주셨으면', '3반은 피해주시고 5반으로'].forEach((x) => {
      const m = maskForAi(`류미르랑 권솔길 ${x}`, draft());
      expect([sentText(m), m.odd]).toEqual([`학생1랑 학생2 ${x}`, {}]);
    });
    ['피해 학생', '피해를 입어서', '피해자라', '피해라'].forEach((x) => {
      const m = maskForAi(`류미르는 ${x} 권솔길이랑 분리`, draft());
      expect([x, sentText(m), m.odd]).toEqual([x, expect.not.stringContaining('피해'), { 1: true, 2: true }]);
    });
    // 부탁까지 붙여 써서 함께 빠졌으면 다시 보게 한다
    expect(maskForAi('류미르 권솔길 학폭분리', draft()).odd).toEqual({ 1: true, 2: true });
  });
  it('앞뒤에 다른 말을 붙여 쓰거나, 두 글자 이름을 띄어 쓰거나, 구분 글자가 붙은 이름도 나가지 않는다', () => {
    const d = draft(['류미르A', '권솔길', '김하늘별', '이솔', '심푸름(전입)']);
    ['2학년류미르랑', '3반의류미르는', '1반미르는', '류미르랑', '류미르a랑', '미르가', '하늘별이', '늘 김하늘별은', '이 솔이랑', '이솔아', '이솔이형', '푸름이랑', '「솔길이요」', '😀미르예요', '류ㆍ미ㆍ르', '류\u00ad미르', '솔길동생이'].forEach((w) => expect([w, sent(`꼭 ${w} 따로 해 주세요`, d)]).toEqual([w, expect.not.stringMatching(/미르|솔길|하늘별|이솔|솔|푸름/)]));
    ['노을이에요', '노을인데요', '노을까지', '노을아', '노을ㅠㅠ', '2학년노을이랑', '우리반노을도', '한*노을', 'nguyen van an이랑', '김 별이랑'].forEach((w) => expect([w, sent(`류미르랑 싸운 애는 ${w} 분리`, d)]).toEqual([w, expect.not.stringMatching(/노을|nguyen|별/i)]));
  });
  it('병이나 건강, 학교폭력, 가정 사정은 나가지 않는다', () => {
    ['우울증이', '공황장애가', 'ADHD가', '천식이', '수술을', '병원에', '약을', '학교폭력으로', '학폭', '왕따를', '피해자라', '가해자라', '이혼해서', '한부모라', '기초수급이라', '아버지가 돌아가셔서', '가정사가', '자해를', '경찰에', '특수반이라', '학 폭이', '조울증이', '위클에', '새엄마가', '병이'].forEach((x) =>
      expect([x, sent(`류미르는 ${x} 있어서 2반으로`)]).toEqual([x, expect.stringMatching(/^학생1는 (?:아버지가 )?\(뺌\) 있어서 2반으로$/)])
    );
  });
});

describe('AI에 보내기 전에 가리기: 평소 말은 그대로', () => {
  it('가정 사정처럼 두 낱말로 적은 것도 빠진다', () => {
    expect(sent('류미르 가정 사정으로 2반')).toBe('학생1 (뺌) 2반');
    expect(sent('류미르 집안 문제가 있어서 2반')).toBe('학생1 (뺌) 있어서 2반');
    expect(sent('류미르 약 먹어서 2반')).toBe('학생1 (뺌) 2반');
  });
  it('부탁과 까닭을 평소 말로 적으면 이름만 번호로 바뀐다', () => {
    const bad: string[] = [];
    [
      '류미르는 1반 안될거 같아. 다른 반으로 바꿔줘',
      '류미르는 수업 시간에 너무 떠들어서 권솔길이랑 떨어뜨려 주시면 감사하겠습니다',
      '한 반에 두면 수업 분위기가 안 좋아져요. 류미르, 권솔길은 서로 떨어지게 해 주세요',
      '류미르는 조용한 성격이라 활발한 친구들이 있는 반으로 보내 주세요',
      '중학교 때부터 친한 사이라 류미르와 권솔길은 붙여 주세요',
      '가정 시간에 같은 조였어요. 류미르 권솔길 붙여 주세요',
      '다음주에 학부모 상담이 있으니 류미르는 2반으로 해 주세요',
      '과학대회 준비를 같이 해요. 류미르 권솔길 같은 반',
      '류미르가 하나 더 추가해 달래요. 별거 아니에요',
      '목소리가 커서 시끄러워요. 류미르 권솔길 떼 주세요',
      '감정은 상하지 않게 류미르만 조용히 옮겨 주세요',
      '류미르는 이동하는 수업이 많아서 앞반이 좋겠어요',
      '쌍둥이 형제예요. 류미르 권솔길은 서로 다른 반으로',
      '어려운 부탁이지만 정한 대로 류미르는 4반이면 좋겠어요',
      '더 나은 반이 있으면 류미르를 옮겨 주세요',
      '한동안 조용했는데 류미르가 다시 장난치는 일이 많아졌어요',
      '인원수를 맞춰야 하니까 차라리 류미르를 과중반으로 보내 주세요',
      '류미르를 3반으로 보내 주시길 바랍니다. 부모님이 3반을 원하세요',
      '류미르랑 권솔길이랑 함께해요 안맞아요 어울려요 장난쳐요',
      '류미르, 이번에는 3반으로 갈라주라',
      '류미르 권솔길 이간질해요 단짝이라 도서관도 같이 가요',
      '전교회장이라 바빠요. 학교회의 때문에 류미르는 1층 반으로',
      '어제 학부모님과 상담했는데 류미르는 3반을 원해요',
      '선호하는 과목이 같은 류미르 권솔길, 민주적인 온화한 선생님 반으로',
      '아파트가 같아서 등하교를 같이 해요. 류미르 권솔길 같은 반'
    ].forEach((t) => {
      const want = t.replace(/류미르/g, '학생1').replace(/권솔길/g, '학생2');
      const got = sent(t, draft(['류미르', '권솔길']));
      if (got !== want) bad.push(`${t} → ${got}`);
    });
    expect(bad).toEqual([]);
  });
  it('번호만 남으면 부탁하는 말이 없다고 안다', () => {
    const ask = (t: string): boolean => hasAsk(maskForAi(t, draft()));
    ['류미르', '류미르랑 권솔길', '류미르는', '류미르 우울증', '홍길동이랑 류미르', '1반 류미르', '류미르 학생', ''].forEach((t) => expect([t, ask(t)]).toEqual([t, false]));
    ['류미르 2반', '류미르 분리', '류미르는 다른 반으로', '류미르 ↔ 권솔길', '류미르 X 권솔길', '류미르 권솔길같이', '류미르,권솔길분리'].forEach((t) => expect([t, ask(t)]).toEqual([t, true]));
    const m = maskForAi('류미르 분리', draft());
    expect(hasAsk(m, { [`0-${m.lines[0].findIndex((t) => t.t === '분리')}`]: true })).toBe(false);
  });
});

it('앱의 학생 정보에서 모든 학년 학생, 담임, 수업 선생님 이름을 모은다', () => {
  const data = {
    students: [{ name: '한노을' }],
    homerooms: [{ teacherName: '장가온(부장)' }],
    timetable: { courses: [{ teacher: '문지원, 조태양' }, { teacher: '김별A' }, { teacher: '' }], students: [{ name: '류미르', formalName: '류미르A' }] }
  } as unknown as Parameters<typeof peopleOf>[0];
  expect(peopleOf(data).sort()).toEqual(['김별', '류미르', '문지원', '장가온', '조태양', '한노을']);
  expect(peopleOf(data)).toBe(peopleOf(data));
});
