import { ICaDraft, ICaStudent } from './classAssign';
import type { IAppData } from './config';

/**
 * 담당자가 적은 글에서 AI(코파일럿, 클로드)에 보내지 않을 것을 가린다.
 * 사용자 2026-12-28 "그냥 일반적인 말 다 가도록 해줘": 평소 말은 모두 보내고 아래 것만 가린다.
 * - 이 배정의 학생 이름과 학번은 번호(학생1, 학생2 …)로 바꾼다.
 * - 앱에 있는 다른 학년 학생과 선생님 이름, 학번·수험 번호·전화번호 같은 긴 숫자, 점수와 등급은 뺀다.
 * - 병이나 건강, 학교폭력, 가정 사정처럼 민감한 말은 뺀다(SENSITIVE).
 * - 명단에 없지만 이름으로 보이는 말은 가려 두고, 이름이 아니면 담당자가 눌러서 보낸다.
 * 뺀 자리에는 (뺌)이라고만 적어, AI가 짐작해 채우지 않게 한다.
 */
export interface ICaToken {
  /** 화면에 보일 글(원래 글) */
  t: string;
  /** stu = 학생 번호로 바뀜, ok = 그대로 보냄, cut = 빼고 보냄, maybe = 이름으로 보여 가려 둠(담당자가 눌러서 보낼 수 있음), gap = 빈칸과 문장 부호 */
  kind: 'stu' | 'ok' | 'cut' | 'maybe' | 'gap';
  /** 학생 번호 */
  n?: number;
  /** 사람 이름이라 뺐음(민감한 말이나 숫자가 아님) */
  name?: boolean;
}
export interface ICaWho {
  n: number;
  /** 이 번호가 뜻하는 학생(이름이 같으면 여럿) */
  ks: string[];
  /** 성 없이 적었거나 같은 이름이 여럿이라 확인이 필요함 */
  unsure?: boolean;
}
export interface ICaMasked {
  lines: ICaToken[][];
  who: ICaWho[];
  /** 이름으로 보이는 말이나 셋 넘는 학생의 민감한 까닭을 뺀 문장에 나온 학생: 분리인지 같은 반인지 담당자가 꼭 봐야 한다 */
  odd: { [n: number]: boolean };
}
/** 담당자가 누른 것('줄-차례'). true = 더 지움, false = 이름으로 보여 가린 말을 보냄 */
export type CaOff = { [at: string]: boolean };
/** 보내지 않는 말인지 */
export const hiddenAt = (t: ICaToken, off: boolean | undefined): boolean => t.kind === 'cut' || (t.kind === 'maybe' ? off !== false : t.kind !== 'gap' && !!off);

/** 뺀 말이 있던 자리 */
const GONE = '(뺌)';
const W = (s: string): string[] => s.split(/\s+/).filter((x) => !!x);
const setOf = (l: string[]): { [w: string]: boolean } => {
  const m: { [w: string]: boolean } = Object.create(null);
  l.forEach((w) => (m[w] = true));
  return m;
};
/** 부탁할 때 흔히 쓰는 말. 성을 뺀 이름이 이 말과 같으면(예: '모두') 이름인지 알 수 없어 가려 두고 담당자가 고르게 한다 */
const COMMON = setOf(
  W(`
학생 학생은 학생이 학생을 학생입니다 학생이에요 학생과 학생이랑 학생들 학생들은 학생들이 학생들을 친구 친구는 친구랑 친구와 친구들 친구들은 둘 둘은 둘이 둘을 둘도 셋 셋은 셋이 셋을 넷 넷은 넷이 넷을 다섯 두 세 네 명 서로 서로는 모두 전부 각각 각자 이들은 다 같은 다른 다르게 한 반 반은 반이
반을 반에 반에서 반으로 반도 반만 반이면 반이어야 반이었으면 반끼리 학급 학급에 학급으로 한반 한반에 한반으로 옆반 일반반 과중반 일반반은 과중반은 직업반 직업반은 직업반이 직업반을 직업반에 직업반으로 순위 순위로 순위는 꼭 절대 절대로 반드시 무조건 되도록 되도록이면 가능하면 가능한 가급적 웬만하면 좀
제발 그리고 또 또는 및 대신 말고 아닌 빼고 안 못 더 수 있으면 있게 있도록 있어야 있어도 없게 없도록 떼 떼고 떼는 떼면 떼어 떼어서 떼서 떼기 떼야 떼어야 떼줘 떼어줘 떼주세요 떼어주세요 떼놓고 떼어놓고 떼놓아 떼어놓아 떼어놔 떼놔 떼놓기 떼어놓기 떼놓으면 떼어놓으면 떼어놔야 뗍니다 뗄 떼어놓아야
떼어놔줘 떼어놔주세요 떼어놓아주세요 떼어주시면 떼주시면 떼어주면 떼어주셨으면 떨어져 떨어져야 떨어지게 떨어지면 떨어지도록 떨어진 떨어뜨려 떨어뜨려서 떨어트려 떨어트려서 떨어뜨리고 떨어뜨리면 떨어트리면 떨어뜨려야 떨어뜨리기 떨어뜨려주세요 떨어트려주세요 떨어뜨려줘 분리 분리하고 분리해 분리해야 분리하면
분리해서 분리되게 분리되도록 분리시켜 분리시켜야 분리시키고 분리시키면 분리해줘 분리해주세요 분리시켜주세요 분리를 분리하기 분리할 분리하는 분리한 분리했으면 분리하도록 분리하게 분리하세요 분리하여 분리합니다 분리해요 분리해주시면 분리해주면 분리해주셨으면 분리해줬으면 분리해주시기 분리해놓고 분리해두면 분리해놔
분리해둬 분리시켜줘 분리시켜서 분리시키기 분리시킬 분리시켰으면 분리시켜주시면 분리시켜주셨으면 분리되면 분리되어야 분리돼야 분리됐으면 분리되었으면 분리되고 분리된 분리로 분리가 분리는 분리도 분리요 분리하지 분리하지말고 분리하지마 분리하지마세요 분리되지 분반 분반해 분반하면 갈라 갈라서 갈라놓고 갈라놓아
갈라주세요 갈라줘 나눠 나눠서 나누고 나누면 나누어 나눠야 나눠주세요 나눠줘 붙어 붙여 붙여서 붙이고 붙이면 붙이기 붙여야 붙여주세요 붙여줘 붙여주시면 붙여두면 붙여놓으면 함께 같이 함께하게 함께하면 두고 두면 두지 두기 두어 두어야 둬 둬야 둬줘 두세요 두지마 두지마세요 두어주세요 놓고 놓아 놓아야
놓으면 놓지 놔 놔야 놔줘 놔주세요 놓아주세요 놓아줘 넣고 넣어 넣어서 넣으면 넣지 넣어야 넣어주세요 넣어줘 넣어주시면 넣지마세요 넣기 있어선 있으면안 있지 있지않게 묶어 묶어서 묶고 묶으면 묶어주세요 묶어줘 옮겨 옮겨서 옮기고 옮기면 옮기기 옮겨야 옮겨주세요 옮겨줘 바꿔 바꿔서 바꾸고 바꾸면 바꾸기
바꿔주세요 바꿔줘 바꾸어 맞바꿔 맞바꿔주세요 배정 배정해 배정하고 배정하면 배정해주세요 배정해줘 배치 배치해 배치하고 배치하면 배치해주세요 배치해줘 보내 보내주세요 보내줘 가게 가야 하고 하면 하지 하게 하기 하는 하도록 해 해서 해야 해요 해줘 해주세요 해주시면 해주면 합니다 했으면 하지말고 하지마
하지마세요 할 되면 되게 되고 되지 되어야 돼 돼야 돼요 됩니다 되는 되는데 안되고 안되게 안되면 안돼 안돼요 안됩니다 않게 않도록 않으면 않아야 않았으면 말아 말아야 말아주세요 말아줘 마세요 주세요 주시면 주면 줘 줘요 주시기 주십시오 주셨으면 줬으면 좋겠습니다 좋겠어요 좋겠어 좋겠다 좋겠네요 좋아요
좋습니다 좋을 것 거 게 같아요 같습니다 같아 싶어요 싶습니다 바랍니다 바라요 부탁 부탁해요 부탁드려요 부탁드립니다 부탁합니다 부탁해 원해요 원합니다 예요 이에요 입니다 요 외 금지 금지해 금지해주세요 금지로 불가 불가능 안됨 안됨요 됨 제외 제외해 제외하고 제외해주세요 피해 피해서 피하고 피하게 피하기
피하면 피하도록 피해야 피해주세요 피해줘 따로 따로따로 따로요 떨어지지 떼지 떼지말고 떼지마세요 붙이지 붙이지말고 붙지 섞이지 만나지 아니면 아니라 아니고 아니게 아니어도 아니어야 아니도록 아닌데 않아도 않고 안되도록 안되니 하니까 되니까 안되니까 같은반 같은반이 같은반에 같은반은 같은반으로 같은반이면
같은반이어야 다른반 다른반이 다른반에 다른반으로 다른반이면 다른반이어야 합반 X x 될 안될 안될것 안될거 안될꺼 안될듯 될까 될까요 될지 될듯 될듯해 될것 될거 듯 듯해 듯해요 듯합니다 듯싶어 듯싶어요 것같아 것같아요 것같습니다 것같은데 거같아 거같아요 거같습니다 거같은데 꺼같아 같애 같애요 같은데
같은데요 같네 같네요 같다 같음 꺼 걸 되겠어 되겠어요 되겠습니다 되겠는데 되겠는데요 되겠네 되겠네요 되겠다 되겠지 안되겠어 안되겠어요 안되겠습니다 안되겠는데 안되겠네 안되겠네요 안되겠다 안된다 안되는 안되지 안되는데 된다 됐으면 되었으면 되나 되나요 되네요 낫겠어 낫겠어요 낫겠습니다 낫겠다 낫겠네
낫겠네요 낫지 좋을것 좋을거 좋을듯 좋을듯해 좋을듯해요 좋을까 좋을까요 좋겠는데 좋겠는데요 좋겠네 좋겠습니다만 않을 않는 않는게 않겠어 않겠습니다 말자 말았으면 빼 빼줘 빼줘요 빼주세요 빼주시면 빼주십시오 빼줬으면 빼줄래 빼줄래요 빼야 빼면 빼기 빼는 빼는게 빼자 빼도 빼라 뺐으면 뺄 빼고싶어 빼고싶어요
옮겼으면 옮길 옮기는 옮기는게 옮겨라 옮겨도 옮겨줄래 옮겨줄래요 옮기자 옮겨줬으면 옮겨주시면 바꿀 바꿨으면 바꾸는 바꾸는게 바꿔야 바꿔도 바꾸자 바꿔줄래 바꿔줄래요 바꿔줬으면 바꿔주시면 맞바꾸기 맞바꾸고 맞바꾸면 맞바꿔줘 맞바꿔줘요 교체 교체해 교체해줘 교체해주세요 교환 교환해 교환해줘 교환해주세요 이동
이동해 이동해줘 이동해주세요 이동하고 이동하면 이동시켜 이동시켜줘 이동시켜주세요 이동했으면 보내고 보내면 보냈으면 보내야 보낼 보내자 보내기 보내는 보내는게 보내줬으면 보내주시면 보내줄래 넣는 넣는게 넣을 넣었으면 넣자 넣어줬으면 넣어줄래 뒀으면 두었으면 두는 두는게 두자 둘까 놓는 놓는게 놔둬 놔두고
놔두면 놔두지 있는 있는게 있을 있기 있지말고 있었으면 있으면안돼 있으면안돼요 있으면안됨 없는 없으면 없었으면 갔으면 가면 가지 가도록 갈 가는게 가능 가능할까 가능할까요 가능한지 가능해 가능해요 가능한가요 해줄래 해줄래요 해줄 해주라 해줘라 해줬으면 해주셨으면 해주고 해주실 해도 하자 하는게 하는것 할까
할까요 할게요 싶은데 싶네요 싶다 싶은데요 혹시 그냥 일단 우선 먼저 이왕이면 바로 아예 조금 정말 진짜 아무 아무반 아무반이나 아무데나 아무데도 어디든 어느 어떤 반이든 상관없이 필요 필요해 필요해요 필요합니다 필요가 다른데 다른데로 다른곳 다른곳으로 딴 딴반 딴반으로 데 데로 곳 곳에 곳으로 쪽 쪽으로
원래 원래대로 그대로 얘는 걔는 얘를 걔를 얘랑 걔랑 두명 두명을 자리 자리를 바꿔치기
`)
);
/** 이름으로도 쓰지만 보통은 이름이 아닌 말. 이름처럼 쓴 자리(학생 옆, '지원이랑')가 아니면 그대로 보낸다 */
const PLAIN = setOf(
  W(`
지원 정도 우주 사랑 보람 소원 정의 이유 하나 상호 인성 태양 성원 지운 채운 정한 진성 상원 재원 지상 지형 무진 서원 경호 태우는 지우는 재우는 태우고 지우고 재우고 모자람 보라고 보라는 보라니 보라면 보라며 나은지 나은데 나은데요 어려운 두려운 고마운 사나운 다운 진주 수정 성실 온유 은총 이해 우리 사이 미리 아이 이상 이하 이후 이전 이번 다시 진짜 정리 기준 정원 인원 성적 시도 이동 자리 가지 유지 보호 도움 고민 우선 지금 이제 현재 주로 서로 전부 전체 일부 조금 자주 여기 저기 거기 어디 언제 이름 아래 가운데 중간 다음 처음 마음 기분 노력 관심 관계 이야기 말씀 의견 생각 부모 아버지 어머니 친구 형제 선배 후배 담임 교사 학생 학교 학년 학기 수업 시간 교실 동아리 자습 체육 음악 미술 과학 수학 영어 국어 사회 역사 물리 화학 생명 지구 기초 심화 선택 과목 내신 수능 모의 진로 진학 대학 상황 문제 경우 이런 그런 저런 어떤 무슨 모든 여러 다른 같은 가장 제일 아주 매우 너무 정말 거의 항상 계속 자꾸 가끔 아직 이미 벌써 먼저 나중 최근 작년 올해 내년 오늘 어제 내일 아침 점심 저녁 하지 하면 해도 하자 보다 나도 저도 가도 이라 이어 이유 유난 조용 활발 성격 태도 분위기 성향 정신 집중 방해 소음 장난 대화 말투 도우 조심 주의 신경 배려 안정 안전 사고 위해 위한 대해 대한 통해 가능 불가 필요 중요 원래 새로 바로 아예 혹시 만약 차라리 오히려 특히 역시 물론 사실 거의 약간 한번 두번 하루 주일 이주 한주 한명 한반 전원 전학 전입 전출 복학 휴학 자퇴 남자 여자 남학생 여학생 반장 부장 회장 임원 주번 당번 조장 모둠 조원 짝꿍 옆자리 앞자리 뒷자리 창가 복도 화장실 매점 급식 기숙사 통학 버스 지하철 거리 동네 아파트 중학교 초등학교 고등학교 출신 인문 자연 예체능 이과 문과 과중 일반 직업 특성 신청 안내 확인 결과 배정 배치 편성 구성 조정 조절 비율 균형 차이 평균 최고 최저 상위 하위 중위 우수 부진 미달 향상 하락 유의 인정 인사 감사 부탁 요청 요구 희망 원하 원해 선호 기피 회피 주기 주고 보내 보고 두고 놓고 서로서로
`)
);
/** 흔한 이름(성을 뺀 것). 이 뒤나 앞에 성과 토씨가 붙은 말은 명단에 없어도 이름으로 본다 */
const GIVEN = setOf(
  W(`
민준 서준 도윤 예준 시우 하준 지호 주원 지후 준우 준서 건우 도현 현우 지훈 우진 선우 서진 유준 연우 은우 시윤 승우 민재 현준 윤우 승현 준혁 지환 승민 시후 민성 진우 지우 유찬 수호 이준 정우 민규 준영 승준 은찬 윤호 지안 민우 예성 지원 동현 재윤 한결 시현 태윤 지한 윤재 성민 민찬 규민 재민 태민 현수 재원 성현 지성 태현 민석 준수 재현 우빈 도훈 동하 성준 승윤 민호 승호 성우 지율 태양 도경 찬영 경민 상민 상현 재영 재훈 재호 재혁 재성 동훈 동욱 동건 동민 동윤 동규 영훈 영민 영호 영재 영준 정훈 정민 정현 정호 정환 정빈 종현 종민 종혁 진호 진혁 진서 진영 진수 진성 창민 창현 창훈 태훈 태호 태영 태우 태준 태경 태원 태수 형준 형우 형진 현민 현성 현석 현빈 현진 현호 현서 현규 혁준 호준 호진 홍준 효준 효민 효재 휘성 희준 희찬 희성 광민 광호 규현 규빈 규성 기현 기범 기훈 기태 경수 경훈 경호 강민 강현 강준 건호 건희 건영 관우 근우 근호 길동 나훈 남준 남규 다빈 다훈 대현 대호 대성 도연 도영 도원 도균 도은 두현 라온 명진 명호 무진 문수 문성 미르 민국 민기 민서 민수 민영 민욱 민철 민혁 민형 범준 범수 병준 병호 병훈 보현 봉준 상우 상욱 상원 상윤 상준 상진 상호 상훈 서원 서호 서우 서윤 석현 석준 석진 선호 선빈 성빈 성원 성윤 성재 성진 성철 성호 성훈 성환 세준 세훈 세현 세민 세진 소울 송현 수민 수빈 수현 수혁 수환 순호 승기 승빈 승원 승재 승주 승찬 승철 승훈 승환 시온 시원 시환 시영 신우 신영 연준 연호 영진 영수 영우 영찬 영환 예찬 예훈 예빈 완우 용준 용현 용호 용진 용훈 우석 우성 우재 우찬 우혁 우현 원준 원빈 원재 원호 유빈 유민 유성 유진 유현 윤성 윤서 윤찬 윤수 은성 은호 은재 은혁 인호 인우 인서 인성 인준 일우 재빈 재석 재승 재용 재욱 재우 재준 재진 재하 재형 재환 정욱 정윤 정재 정준 정한 정혁 제민 제현 종원 종우 종훈 주안 주영 주완 주찬 주혁 주현 주형 주호 주환 준모 준민 준상 준성 준식 준용 준원 준태 준하 준현 준형 준호 준환 준희 지민 지범 지빈 지상 지석 지섭 지수 지승 지완 지용 지욱 지운 지윤 지은 지혁 지현 지형 지홍 진규 진욱 진환 찬민 찬우 찬혁 찬호 찬희 창우 창준 채민 채운 채원 철민 철수 철우 충현 태성 태균 태빈 태규 태건 태림 태인 하람 하민 하빈 하진 하윤 하율 하늘 한빈 한별 한솔 한준 한울 해성 해준 해찬 형민 형석 형욱 형주 형찬 혜성 호영 호연 화평 환희 훈민 희수 희민 희원 희재
서연 서윤 지아 하은 민지 수아 채원 지유 다은 은서 예은 수빈 소율 예린 하린 소윤 예원 지은 유나 가은 윤아 수연 나은 서영 서현 유진 채은 다인 예서 수진 지영 은지 은영 미경 미영 영희 현정 현주 현아 혜진 혜원 혜린 보라 보미 나연 나현 다연 다현 세은 세아 아린 아영 유림 은비 은채 은혜 정은 정아 정연 주희 지혜 진아 진희 태희 하영 효진 희진 솔길
`)
);
/** 이름에 흔히 쓰는 글자. 성 뒤에 이 글자 둘이 오면(홍길동) 흔한 이름이 아니어도 이름으로 본다 */
const NAMING = setOf(Array.from('강건경규근기나남다도동라람래려령로리린마명모미민바범별병보빈빛산상새서석선설섬성세소솔송수슬승시신아안애양언여연영예오온완용우욱운웅원월유윤율은을이인일자재정제조종주준중지진찬창채천철초춘태하한해향현형혜호홍화환효훈휘희길덕만식열택환광구국권균학혁협필탁균란룡숙순옥옹'));
/** 그중 토씨나 말끝으로도 쓰는 글자('기본은', '정해서')라 이름 끝 글자로만 보지 않는다 */
const ENDING = setOf(Array.from('은이인로도만해서라지자나기고시한여려면아의을식성하예다길일신란상한니중'));
/** 이름처럼 생긴 세 글자 낱말 */
const WORD3 = setOf(
  W(`
차라리 상위권 중위권 하위권 기간제 최우선 제자리 한자리 어린애 어리광 우리아 우리애 우리반 고정석 배려석 장기자 소규모 주도권 한동안 가려진 갈라진 기다린 사라진 부서진 모자란 정해진 전해진 변해진 강해진 심해진 진지한 가로수 가로채 가솔린 가오리 감마선 경호원 고용주 공로상 공산주 구미호 구설수 구세주 국정원 국제선 기나길 기다리 기하학 노하우 도화선 동서양 동영상 모성애 모양새 목도리 목소리 민주주 방조제 변호인 복강경 부동산 빈자리 사다리 사이다 사형수 상승세 상한선 선보일 소유주 시원시 안보리 안식일 여신상 오소리 온종일 우월주 원자재 유람선 유산균 유산소 유인원 유조선 유태인
이나마 이슬람 이재민 인도주 장신구 전국구 제국주 조선소 조종석 좌우명 지나오 지나온 하소연 하수구 한국학 승조원 기다려 고구마 지하철 연구원 연구소 연구진 남자애 여자애 옥수수 방송국 공화국 경제학 심리학 선진국 도우미 원주민 우수상 장려상 연수원 모바일 예산안 고시원 주유소 우주선 손수건 진미채 은하수 양로원 전기세 추기경 모조리 고아원 문학상 도다리 우수수 예정일 현미경 유일신 신인상 오솔길 최강국 경영학 유리창 지도원 정수리 문화재 문화원 문화제 지리학 성리학 경영진 인원수 국제중 정보국 정보원 여학생 원로원 이상향 변화구 손재주 여성상 은연중 천리마 지하수 전화국 전화선 조리원 정보학 구성원 지지리 유명세 지휘소 모서리 천동설 지동설 지구상 전전긍 이중주 인구수 인구학 임원진 임상학 손아래 위아래 미리미
주연상 조연상 지도안 연월일 기지국 배수구 봉우리 봉오리 유리병 진동수 양다리 백일홍 노을빛 최종일 최종안 조정안 기준안 기준선 전자동 반자동 도시민 구성안 제조일 제철소 조리실 한세상 한평생 지리산 한라산 남산길 전교조 연예인 원산지 주인공 공부방 조용조 하나하 이리저 여기저 한우리 새소리 성소수 국영수 전용선 지정석 우선주 신경원 정중동 안정세 이제야 정신병 조현병 성인병 임원수 인원제 정원수 정원제 오로지 구만리 조조영
`)
);
/** 뒤에 토씨나 '하다'가 붙으면 이름처럼 보이는 두 글자 낱말('가정은', '이동하는') */
const WORD2 = setOf(
  W(`
가정 감정 고정 공정 구정 국정 규정 기정 단정 도정 동정 부정 사정 상정 선정 설정 성정 시정 심정 엄정 여정 예정 왕정 우정 원정 정정 제정 지정 진정 천정 추정 표정 한정 함정 가동 감동 공동 구동 기동 노동 목재 박동 반동 방재 변동 부동 부재 서재 석재 소동 소재 시동 연동 연재 우동 유동 이동 인재 전동 제동 제재 주동 주재 진동 천재 태동 표준 정보 홍보 양보 국보 전보 제보 유보 예보 형제 자제 남자
`)
);
/** 병이나 건강, 학교폭력, 가정 사정처럼 밖으로 나가면 안 되는 말(낱말에 들어 있으면 그 낱말을 뺀다). 부탁하는 말까지 지우지 않게 짧게 둔다 */
const SENSITIVE = new RegExp(
  W(`
우울 조울 불안장애 불안증 정서불안 공황 조현 자폐 분노조절 트라우마 발작 ptsd 장애(?!물) 발달지연 adhd 틱증상 틱장애 정신과 정신병 정신질 정신적 심리적 심리치료 심리검사 상담치료 심리상담 위클래스 위센터 위클 wee 치료 진단(?!평가|고사) 투약 복용 입원 퇴원 수술 병원 질환 질병 지병 투병 난치병 증후군 희귀 당뇨 천식 뇌전증 (?<!이)간질 알레르기 알러지 아토피 백혈 심장 강박 거식 폭식 불면증 난독 난청 (?<!시)청각 휠체어 아프 아파(?!트) 아픈 아팠 자살 특수교육 특수학급 특수반 도움반 도움실 특교 통합학급
폭력 폭행 학폭 피해자 피해학생 괴롭 왕따 따돌 은따 셔틀(?!버스) 몰카 접근금지 서면사과 성추행 성폭 성희롱 성범죄 협박 갈취 때리 때려 때렸 때린 스토킹 경찰(?!대|행정|관) 고소장 소송 (?<!모의)재판 징계 선도위 퇴학 강전 강제전학 소년원 보호관찰 범죄 도벽 훔치 훔쳐 훔쳤 훔친 가출 교권 극단적 도박 마약 흡연 담배
이혼 재혼 사별 한부모 조손 조부모 새아빠 새엄마 새아버지 새어머니 편모 다문화 탈북 결손가정 새터민 난민 입양 보육원 위탁가정 보호시설 기초생활 기초수급 수급자 차상위 저소득 교육비지원 사배자 가난 파산 실직 사망 부친상 모친상 돌아가셔 돌아가신 돌아가셨 돌아가심 장례 학대(?!회|학|로|표|비|상) 방임 가정사 가정환경 가정형편 가정불화 집안사정 종교 기독교 불교(?!재) 천주교 성당 임신 동성애 성전환 성정체성 성소수
`).join('|'),
  'i'
);
/** 낱말 처음부터 맞아야 하는 민감한 말('추가해', '다음주', '전교회장'까지 지우지 않게) */
const SENSITIVE_WORD = /^(?:(?:가해|자해|음주|고소|절도|편부|교회|국적|별거(?!나|든|아|없|는|야|라)|건강(?!하고|한|하게|해)).*|약을|약도|약은|암|암이|암은|암에.*|암으로|형편(?:이|은|도|상)|특수|발달|가정(?:이|에|의|인|에서|이라|이라서)|자퇴.*|정학(?!년).*|증상.*|틱|틱이.*|병|병이|병은|병을|병도|병으로|병이라.*|상담(?:을|도|은)?받.*|(?!물병|꽃병|유리병|보병|사병|기병|상병|젖병).+병(?:이|을|은|도|으로|이라|이라서)?)$/;
/** 두 낱말이 이어져야 민감한 말('가정 사정', '약 먹어서', '상담 받고') */
const PAIRED: [RegExp, RegExp][] = [
  [/^(?:가정|집안|가족)(?:의|에|적)?$/, /^(?:사정|문제|형편|환경|불화|폭력|상황|일(?:이|로|때문|$)|사$|내$)/],
  [/^약(?:을|도)?$/, /^(?:먹|복용)/],
  [/^상담(?:을|도|은)?$/, /^(?:받|치료)/],
  [/^불안(?:이|도)?$/, /^(?:심|커)/],
  [/^심리$/, /^(?:상담|치료|검사)/],
  [/^죽고$/, /^싶/],
  [/^병$/, /^때문/]
];
/** 글자를 띄어 쓴 것 */
const SPACED = /(?:학\s+폭|학교\s+폭\s*력|우\s+울|왕\s+따)[가-힣]*/g;
/** 두 글자 이름 뒤에 말하듯 붙는 말('민준이라서', '서연이에요', '지훈엄마가') */
const SPOKEN = /^(?:이?네(?:가|랑|는)?|이?라서|이?라|(?:이고|이?고요)|인데요?|이?죠|이?지요|이?거든요|이?잖아요|이?니까요?|이?라면|만큼|이?래요|(?:이랑|랑|이는|는|이도|도|이만|만|은)요|이에요|예요|이요|이?만?이?라도|이?(?:까지|조차|마저)(?:도|는)?|이?지만|이?뿐.*|때문.*|까지.*|부터.*|입니다|엄마.*|아빠.*|어머니.*|아버지.*|학생.*|선배.*|동생.*|쌤.*)$/;
/** 이름만 부를 때 붙는 나머지 토씨('건우로', '유찬이나', '준서보단') */
const LOOSE = /^이?(?:으?로(?:는|도|만)?|나|보단|와의|과의|아|야|요)$/;
/** 뒤에 무엇이든 이어질 수 있는 말은 토씨까지만('도윤동생서준이'의 뒤 이름이 묻혀 나가지 않게). '노을쌤'은 선생님일 수 있다 */
const OPEN = /^(?:이?뿐|때문|까지|부터|엄마|아빠|어머니|아버지|학생|선배|동생|쌤)(?!(?:이|가|는|은|을|를|도|만|랑|이랑|한테|께서|에|이라|이라서|이에요|이요|입니다)?$)|^쌤/;
const DIGIT = /\d/;
const HANGUL = /[가-힣]/;
/** 그대로 보내는 숫자: 반, 명, 순위, 날짜처럼 무엇을 세는지 바로 뒤에 적은 두 자리까지의 수와 학년도. 나머지(점수, 등급, 번호, 전화번호)는 뺀다 */
const UNIT = '(?:반|명|학년|학기|순위|월|일(?!등|거|걸|것|듯|지|까(?!지)|텐|때)|번째|주|시|분(?!의)|층|교시|년|개|가지|쪽|조|차|회|달|지망|자리|(?:안|건|쌍)(?=$|이|을|은|으로|만|도|중|의|씩|에서)|인(?=$|씩|은|만|까지|당|이|을|으로|방|조|실|반|끼리|의|에|도))';
const NUMBER = new RegExp(`^(?:(?:신|구|새|제|일반|과중|직업|약|총|딱|한|최대|최소|지금|현재|옆|앞|뒤)?\\d{1,2}(?:[,.:·~]\\d{1,2})*${UNIT}|제\\d(?!\\d)|(?:중|고|초)[1-6](?!\\d)|20[23]\\d(?:학년도|년)|1:1)`);
/** 숫자 없이 적은 성적 */
const RANKED = /^(?:[A-Ea-e]|[일이삼사오육칠팔구])등급|^[A-E]\+?$|^(?:전교|반에서)?(?:[일이삼]|꼴)등(?:$|[은이을도만인으])|^(?:백|만|빵|영)점|^[일이삼사오육칠팔구]?십[일이삼사오육칠팔구]?[점등]|^(?:꼴찌|최하위)/;
/** 띄어 쓴 숫자 뒤에 오는 단위('3 반', '1 순위로'). '반장', '반드시'는 아니다 */
const COUNTED = /^(?:반(?!장|대|드|영|응|복|면|값|찬|납|말|성|환|항|칙|평균|에서상위)|학년(?!부)|학기|순위|명(?!단)|번째|월(?!요)|년|층|교시|주(?!말|변|로|의)|개)/;
/** 바로 뒤의 숫자가 성적이나 번호인 말 */
const MARKS = /(?:점수|원점수|평균|내신|등급|등수|석차|전교|상위|하위|국어|수학|영어|과학|사회|국사|한국사|물리|화학|생명|지구과학|성적|시험|고사|중간|기말|국영수|탐구|총점|합계|백분위|정보|한문|일본어|중국어|번호|수행|수행평가|환산|총점수)(?:은|는|이|가|도|만|에서)?$/;
/** 학생 이름 바로 뒤에 붙는 말 */
const PART = /^(?:학생|군|님|씨)?(?:이)?(?:들)?(?:이랑|랑|하고|하곤|과|와|은|는|이|가|을|를|도|의|에게|에겐|한테|한텐|만|끼리|이는|이가|이를|이도|이와|이하고|네|네가|네랑|뿐.*|때문.*|이?지만|인데요|이?고요|이?죠|이?지요|이?거든요|이?잖아요|이?니까요?|이?라면|만큼|이?래요|으?로|으?로부터|와의|과의|으?로서|에게서|한테서|부터|까지|만?이?라도|이(?:까지|조차|마저)|밖에|보다|처럼|같은|같이|같아서|말고|빼고|대신|때문에|때문|이나|나|마저|조차|께서|이든|든|이라|라|이라서|라서|이면|이고|고|인데|이며|야|이야|요|이요|입니다|임|이에요|예요|이라는|라는|이라고|라고|이야|아|분리.*|따로.*|함께.*|떼.*|붙.*)?(?:는|도|만|은)?요?$/;
/** 성을 뺀 이름 뒤에 붙는 말(보통 낱말과 헷갈리지 않게 좁게 본다) */
const SHORT = /^(?:학생|군|님)?(?:이)?(?:들)?(?:이랑|랑|하고|하곤|과|와|은|는|이|가|을|를|도|의|에게|에겐|한테|한텐|만|끼리|이는|이가|이를|이도|이와|이하고|네|말고|빼고|때문에|보다|처럼|대신)?(?:는|도|만|은)?$/;
const ID = /(?<!\d)[1-3]\d{4}(?!\d)/g;
const esc = (s: string): string => s.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
const bare = (n: string): string => n.normalize('NFC').replace(/\s/g, '');

interface IHit {
  a: number;
  b: number;
  ks: string[];
  unsure?: boolean;
}
interface INames {
  full: { [n: string]: string[] };
  given: { [n: string]: string[] };
  fullRe: [string, RegExp][];
  givenRe: [string, RegExp][];
}
interface IIndex extends INames {
  byId: { [id: string]: string[] };
}
const SURNAME = /(?:^|[^가-힣\d])(?:[김이박최정강조윤장임한오서신권황안송류유홍전고문양손배백허남심노하곽성차주우구민진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예경봉사부가복태목형피두감음빈동온호범좌팽승간상시갈단견당]|남궁|황보|제갈|사공|선우|서문|독고)\s{1,2}$/;
/** 두 글자 성 */
const LONG_SURNAME = /^(?:남궁|황보|제갈|사공|선우|서문|독고|동방|망절)/;
const SURNAMES = '김이박최정강조윤장임한오서신권황안송류유홍전고문양손배백허남심노하곽성차주우구민진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예경봉사부가복태목형피두감음빈동온호범좌팽승간상시갈단견당';
/** 이름 글자 사이에 넣은 빈칸이나 점, 줄표(쉼표처럼 사람을 나누는 것은 아님) */
const SEP = '[^\\p{L}\\p{N},;/&+\\n]{0,2}';
/** 엑셀에서 이름이 같은 학생을 나누려고 붙인 글자('류미르A', '류미르(전입)')를 뗀 이름 */
const plainName = (n: string): string => bare(n.replace(/\(.*?\)/g, '')).replace(/^([가-힣]{2,})[A-Za-z\d]+$/, '$1');
function namesOf(l: { name: string; k: string }[]): INames {
  const full: INames['full'] = Object.create(null);
  const given: INames['given'] = Object.create(null);
  l.forEach((s) => {
    const n = plainName(s.name);
    const all = bare(s.name);
    const put = (m: INames['full'], x: string): void => void ((m[x] || []).indexOf(s.k) < 0 && (m[x] = (m[x] || []).concat(s.k)));
    if (n.length > 1) put(full, n);
    if (all !== n && all.length > 1) put(full, all);
    // 두 글자 넘는 한글 이름에서 성을 뺀 것(이름만 부르는 경우). 네 글자는 성이 한 글자일 수도 두 글자일 수도 있다
    if (/^[가-힣]{3,5}$/.test(n)) {
      if (LONG_SURNAME.test(n) && n.length > 3) put(given, n.slice(2));
      else put(given, n.slice(1));
    }
  });
  const list = (x: string[], spaced: boolean): [string, RegExp][] =>
    x.sort((a, b) => b.length - a.length).map((n) => [n, new RegExp(spaced && n.length > 2 && /^[가-힣A-Za-z]+$/.test(n) ? Array.from(n).map(esc).join(SEP) : esc(n), 'giu')]);
  return { full, given, fullRe: list(Object.keys(full), true), givenRe: list(Object.keys(given).filter((n) => !COMMON[n] && !full[n]), false) };
}
/** 학생 명단에서 한 번만 만든다(글자를 적을 때마다 다시 만들지 않게) */
const indexes = new WeakMap<ICaStudent[], IIndex>();
function indexOf(d: ICaDraft): IIndex {
  const was = indexes.get(d.list);
  if (was) return was;
  const byId: IIndex['byId'] = Object.create(null);
  d.list.forEach((s) => s.id && (byId[s.id] = (byId[s.id] || []).concat(s.k)));
  const out: IIndex = { byId, ...namesOf(d.list) };
  indexes.set(d.list, out);
  return out;
}
/** 이 배정 밖의 사람(다른 학년 학생, 선생님) 이름 */
const others = new WeakMap<string[], INames>();
function othersOf(l: string[]): INames {
  const was = others.get(l);
  if (was) return was;
  const out = namesOf(l.map((name) => ({ name, k: '' })));
  others.set(l, out);
  return out;
}
const LETTER = /[가-힣A-Za-z]/;
/** 보이지 않는 글자 */
const UNSEEN = new RegExp(['\u00ad', '\u115f', '\u1160', '[\u200b-\u200f]', '[\u202a-\u202e]', '[\u2060-\u2064]', '\u3164', '[\ufe00-\ufe0f]', '\ufeff'].join('|'), 'g');
const NOT_LETTER = new RegExp('[^\\p{L}\\p{N}]', 'gu');
/** 이름 바로 앞에 붙여 쓰는 말('1반류미르', '2학년류미르', '3반의류미르') */
const BEFORE = /(?:\d\s*반의?|학생|\d\s*번째?|\d\s*학년|(?:저희|우리|옆|과중|일반|직업)반|전학생|반장)$/;
/** '지훈이랑', '지훈이는'처럼 받침 있는 이름에만 붙는 토씨 */
const called = (n: string, part: string): boolean => (n.charCodeAt(n.length - 1) - 0xac00) % 28 > 0 && /^이(?:는|가|를|도|랑|와|하고|한테|한텐|에게|네|나|까지|부터|라도|만|보다|처럼|마저|조차|야|엄마|아빠|어머|아버|형|누나|동생|같은|인데|밖에)/.test(part);
/** 이름이 나온 자리를 찾는다. short = 성을 뺀 이름 */
function scan(text: string, names: [string, RegExp][], of: { [n: string]: string[] }, short: boolean, hits: IHit[]): void {
  const flat = text.replace(NOT_LETTER, '').toLowerCase();
  const free = (a: number, b: number): boolean => !hits.some((h) => a < h.b && b > h.a);
  names.forEach(([n, re]) => {
    if (flat.indexOf(n.toLowerCase()) < 0) return;
    re.lastIndex = 0;
    let q: RegExpExecArray | null;
    while ((q = re.exec(text))) {
      const a = q.index;
      const b = a + q[0].length;
      const head = text.slice(0, a);
      const part = (/^[가-힣A-Za-z]*/.exec(text.slice(b)) || [''])[0];
      if (LETTER.test(text.charAt(a - 1)) && !BEFORE.test(head)) continue;
      // '박 하늘'처럼 성을 띄어 쓴 다른 학생이면 넘긴다
      if (short && SURNAME.test(head)) continue;
      // 이름 뒤에 다른 글자가 이어지면(김민수 → 김민수정) 다른 사람일 수 있어 넘긴다(그 낱말은 뒤에서 통째로 가린다)
      if (!(short ? SHORT.test(part) || (SPOKEN.test(part) && !OPEN.test(part)) || LOOSE.test(part) : PART.test(part)) || !free(a, b)) continue;
      // 성을 뺀 이름이 보통 낱말과 같으면(하나, 이유) '지원이랑'처럼 이름에만 붙는 토씨가 있을 때만 학생으로 본다
      if (short && PLAIN[n] && !called(n, part)) continue;
      // 두 글자 이름에 한 글자가 붙으면(김도은) 세 글자 이름일 수도 있다
      const unsure = short || of[n].length > 1 || (n.length === 2 && (part.length === 1 || !!PLAIN[n] || !!COMMON[n]));
      hits.push({ a, b, ks: of[n], ...(unsure ? { unsure: true } : {}) });
    }
  });
}
function findStudents(text: string, x: IIndex): IHit[] {
  if (!text.trim()) return [];
  const hits: IHit[] = [];
  let m: RegExpExecArray | null;
  ID.lastIndex = 0;
  while ((m = ID.exec(text))) if (x.byId[m[0]]) hits.push({ a: m.index, b: m.index + 5, ks: x.byId[m[0]] });
  scan(text, x.fullRe, x.full, false, hits);
  scan(text, x.givenRe, x.given, true, hits);
  hits.sort((p, q) => p.a - q.a);
  // '10102 류솔길', '류솔길(10102)'은 한 학생
  const out: IHit[] = [];
  hits.forEach((h) => {
    const p = out[out.length - 1];
    const gap = p ? text.slice(p.b, h.a) : '';
    const both = p ? p.ks.filter((k) => h.ks.indexOf(k) >= 0) : [];
    if (p && /^[\s(,/]{0,2}$/.test(gap) && both.length && gap.indexOf('\n') < 0) {
      p.b = /^\s*\(/.test(gap) && text.charAt(h.b) === ')' ? h.b + 1 : h.b;
      p.ks = both;
      if (both.length === 1) delete p.unsure;
    } else out.push({ ...h });
  });
  return out;
}

/** 글자와 숫자가 아닌 것(빈칸, 문장 부호, 이모지)과 'ㅠㅠ', 'ㅎㅎ'. '이○○'의 동그라미는 이름이다 */
const GAP = '(?:[^\\p{L}\\p{N}○]|[ㄱ-ㅎㅏ-ㅣ])';
const WORD = '(?:(?![ㄱ-ㅎㅏ-ㅣ])[\\p{L}\\p{N}○])';
const TOKENS = new RegExp(`\\d+(?:[.,:·~]\\d+)*${WORD}*|${GAP}+|(?:(?!\\d)${WORD})+(?:\\d+(?:[.,:·~]\\d+)*${WORD}*)?|${WORD}+`, 'gu');
const IS_GAP = new RegExp(`^${GAP}+$`, 'u');
const MAIL = /[^\s]+@[^\s]+|https?:\/\/\S+|www\.\S+/g;
/** 전화번호, 1-2-13이나 1/2/13 같은 학년·반·번호 */
const DASHED = /(?<!\d)\d{1,4}\s*[-.]\s*\d{1,4}\s*[-.]\s*\d{1,4}(?!\d|\s*반)|(?<!\d)\d{2,4}\s*-\s*\d{3,4}(?!\d)|(?<!\d)[1-3]\s*\/\s*\d{1,2}\s*\/\s*\d{1,2}(?!\d|\s*반)|(?<!\d)0\d{1,2}(?:[\s-]*\d{2,4}){2,4}(?!\d|\s*반)/g;

/** 앱의 학생 정보에 있는 사람들(모든 학년 학생, 담임, 수업 선생님)의 이름. 이 배정의 학생은 따로 번호로 바꾸므로 겹쳐도 된다 */
const known = new WeakMap<IAppData, string[]>();
export function peopleOf(data: IAppData): string[] {
  const was = known.get(data);
  if (was) return was;
  const m: { [n: string]: boolean } = Object.create(null);
  const add = (x?: string): void =>
    (x || '').split(/[,·/]/).forEach((y) => {
      const n = plainName(y);
      if (n.length > 1 && LETTER.test(n)) m[n] = true;
    });
  (data.students || []).forEach((s) => add(s.name));
  (data.homerooms || []).forEach((h) => add(h.teacherName));
  const t = data.timetable;
  if (t) {
    (t.courses || []).forEach((c) => add(c.teacher));
    (t.students || []).forEach((s) => (add(s.name), add(s.formalName)));
  }
  const out = Object.keys(m);
  known.set(data, out);
  return out;
}

/** 담당자가 적은 글을 AI에 보낼 수 있는 글로 바꾼다. people = 이 배정 밖의 사람 이름(다른 학년 학생, 선생님) */
export function maskForAi(input: string, d: ICaDraft, people: string[] = []): ICaMasked {
  const who: ICaWho[] = [];
  const mine = indexOf(d);
  const rest = othersOf(people);
  const numberOf = (h: IHit): number => {
    const key = h.ks.slice().sort().join();
    const old = who.filter((w) => w.ks.slice().sort().join() === key)[0];
    if (old) {
      if (h.unsure) old.unsure = true;
      return old.n;
    }
    who.push({ n: who.length + 1, ks: h.ks, ...(h.unsure ? { unsure: true } : {}) });
    return who.length;
  };
  const longNames = Object.keys(mine.full).concat(Object.keys(rest.full)).filter((n) => n.length > 2).map((n) => n.toLowerCase());
  // 이름으로 시작하는 말('솔길동생', '노을인데요', '이솔아'). '선호하는', '민주적'처럼 낱말이 이어진 것은 아니다
  const heads = [mine.given, rest.given]
    .map((o) => Object.keys(o))
    .concat([mine.full, rest.full].map((o) => Object.keys(o).filter((y) => y.length === 2)))
    .reduce((a, b) => a.concat(b), [])
    .filter((g) => g.length > 1 && !COMMON[g] && !WORD2[g]);
  const lines = input
    .normalize('NFC')
    .replace(/[\uff01-\uff5e]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(UNSEEN, '')
    .replace(/[\u318d\u30fb\uff65\u2022\u2219]/g, '·')
    .replace(/\r/g, '')
    .split('\n')
    .map((line) => {
      // 줄 앞의 목록 번호는 뺀다('1. 가, 나 분리')
      const text = line.replace(/^\s*(?:\(?\d{1,2}[.)](?!\d)|[①-⑳•▶○●■□*-])\s*/, '');
      const hits = findStudents(text, mine);
      const taken = hits.slice();
      const add = (a: number, b: number): void => {
        if (!taken.some((h) => a < h.b && b > h.a)) taken.push({ a, b, ks: [] });
      };
      [MAIL, DASHED, SPACED].forEach((re) => {
        re.lastIndex = 0;
        let q: RegExpExecArray | null;
        while ((q = re.exec(text))) add(q.index, q.index + q[0].length);
      });
      const plain = taken.length;
      scan(text, rest.fullRe, rest.full, false, taken);
      const out: ICaToken[] = [];
      let pos = 0;
      const put = (t: string): void => (t.match(TOKENS) || []).forEach((x) => out.push({ t: x, kind: IS_GAP.test(x) ? 'gap' : 'ok' }));
      taken
        .map((h, i) => ({ h, i }))
        .sort((p, q) => p.h.a - q.h.a)
        .forEach(({ h, i }) => {
          put(text.slice(pos, h.a));
          const t = text.slice(h.a, h.b);
          if (i < hits.length) out.push({ t, kind: 'stu', n: numberOf(h) });
          else {
            const n = bare(t.replace(/[.·_-]/g, ''));
            // 두 글자 이름이 보통 낱말과 같으면 담당자가 고른다
            out.push(i < plain ? { t, kind: 'cut' } : { t, kind: COMMON[n] || PLAIN[n] ? 'maybe' : 'cut', name: true });
          }
          pos = h.b;
        });
      put(text.slice(pos));
      return hide(out, mine, rest, longNames, heads);
    });
  const m: ICaMasked = { lines, who, odd: {} };
  return { ...m, odd: oddNow(m, {}) };
}
/** 사람 사이를 잇는 말 */
const JOIN = /(?:이랑|랑|하고|와|과)$/;
/** 이름 다음에 오는 부르는 말 */
const TITLE = /^(?:학생|군|양|님|씨|쌤|샘|선생님|선생|담임|부장)(?:님)?(?:이랑|랑|하고|과|와|은|는|이|가|을|를|도|의|에게|한테|만|께|께서)?$/;
/** 토씨를 떼어 본 줄기들(긴 토씨부터) */
const stems = (x: string): string[] => {
  const out: string[] = [];
  for (let i = 2; i <= Math.min(4, x.length); i++) if ((i > 2 ? PART : SHORT).test(x.slice(i)) || SPOKEN.test(x.slice(i))) out.push(x.slice(0, i));
  return out;
};
/** 이름처럼 보이지만 부탁하는 말의 앞머리('주시길', '원하세요', '갈라주라', '안맞아요') */
const ASKING = /^(?:주시|주세|주라|원하|원한|피하|피한|두시|권한다|권하|정하(?![율윤은준람영민])|정한|배정한|조정한|정해|모아|갈라|이간|전하|구하|고르|안[가-힣]+(?:아|어|해|여|려|춰|쳐|혀)|[가-힣]{1,2}(?:해요|해서|해도|하고|하는|하게|돼요|되게))/;
/** 사람 이름에만 붙는 토씨 */
const PERSON = /^(?:이랑|랑|한테|에게|학생|군|님|씨|이는|이가|이를|이도|이와|이하고|이한테|하고|와|과)/;
/** 명단에 없는 사람 이름으로 보이는지. near = 다른 학생과 이어진 자리, title = 바로 뒤에 '학생', '선생님' */
function looksName(x: string, near: boolean, title: boolean): boolean {
  if (/^[A-Z][a-z]{2,}[가-힣]*$/.test(x)) return true;
  if (!/^[가-힣○]+$/.test(x) || COMMON[x] || PLAIN[x]) return false;
  // 김군, 박모군, 이○○, 최선생님
  if (/^[김이박최정강조윤임한오서신권황안송류유홍문손배백허심노]군(?:이랑|이|은|을|도|의|에게|한테|만|과)?$/.test(x)) return true;
  if (new RegExp(`^[${SURNAMES}](?:모군|모양|모씨|씨|쌤|샘|선생님?|○+)(?:이랑|랑|하고|과|와|은|는|이|가|을|를|도|의|에게|한테|만)?$`).test(x) && !/^(?:여선생|남선생|한씨|성씨|양씨|고모양|이모양|한모양)/.test(x)) return true;
  // '노을쌤', '홍길동선생님'(국어쌤, 담임선생님은 이름이 아니다)
  const call = /^([가-힣]{2,4}?)(?:쌤|샘|선생님?)(?:들)?(?:이랑|랑|하고|과|와|은|는|이|가|을|를|도|의|에게|한테|께|께서|만)?$/.exec(x);
  if (call && !COMMON[call[1]] && !PLAIN[call[1]] && !WORD2[call[1]] && !/^(?:보건|기술|한문|윤리|지리|정보|사서|교과|교무실?|학년부?|학생부|학원|옆반|부담임|전담임|원어민|일본어|중국어|새담임|다른반|부장|교감|교장|남자|여자|기간제|상담|담당|특수|전담|수석|생활(?:지도)?|생물|도덕|영양|과외|코치|감독|학주|한국사|지학|.*주임|.*담임|.+부|.+반)$/.test(call[1])) return true;
  if (ASKING.test(x) || /^반(?:이|은|을|보다|마다|으로|도|만|에|끼리|별)/.test(x)) return false;
  return stems(x).some((s) => {
    const tail = x.slice(s.length);
    if (COMMON[s] || (s.length === 4 && !LONG_SURNAME.test(s))) return false;
    if (s.length === 2) {
      return !!GIVEN[s] && (called(s, tail) || near || !PLAIN[s]);
    }
    // 두 글자 낱말에 토씨가 붙은 것('정도가')은 이름이 아니다
    const two = s.slice(0, 2);
    if (PLAIN[s] || ((COMMON[two] || PLAIN[two] || WORD2[two]) && (SHORT.test(x.slice(2)) || /^(?:하[가-힣]|한$|중$|안$|안[은이을]$|시$|라서?$|라[고는]$|예요$|이?래요?$|이?란$)/.test(x.slice(2))))) return false;
    if (SURNAMES.indexOf(s.charAt(0)) < 0 && !SURNAME.test(`${two} `)) return false;
    if (WORD3[s]) return false;
    if (GIVEN[s.slice(-2)]) return true;
    if (s.length !== 3) return false;
    const [a, b] = [s.charAt(1), s.charAt(2)];
    if ((title && !ENDING[b]) || (near && b !== '이' && PERSON.test(tail))) return true;
    if (!NAMING[a] || !NAMING[b]) return false;
    // '홍길동은', '정해진이랑'. 끝 글자가 토씨일 수 있으면 사람에게만 붙는 말이 뒤에 있을 때만
    return !ENDING[b] || ('이인자기식서지라로도하예'.indexOf(b) < 0 && /^(?:이랑|랑|한테|에게|학생|군|님|씨|이는|이가|이를|이도|이와|이하고|이한테)/.test(tail));
  });
}
/** 낱말 뒤에 이어 새 낱말을 만드는 말 */
const DERIVED = /^(?:하(?!고|곤|구|랑|나)|해(?!주)|했|한(?!테|텐|명|번|반)|할(?!머|아)|함(?!께)|되|된|될|됩|돼|시키|시켜|받|적(?!이)|스럽|스러|롭|로운|주의|화|성(?!격|적)|력|원(?!래)|실|회(?!장)|막|서(?!로)|자(?!리)|금|선(?!배|생)|수|광|교육|직)/;
/** 이름, 숫자, 민감한 말을 가린다 */
function hide(l: ICaToken[], mine: IIndex, rest: INames, longNames: string[], heads: string[]): ICaToken[] {
  const solo: { [c: string]: boolean } = Object.create(null);
  Object.keys(mine.full).forEach((n) => {
    const c = n.slice(-1);
    if ((/^[가-힣]{2}$/.test(n) || (n.length === 3 && LONG_SURNAME.test(n))) && (c.charCodeAt(0) - 0xac00) % 28 > 0) solo[c] = true;
  });
  // 외자 이름을 이름만 적은 것('산'), 두 글자 성만 부른 것('남궁이랑')
  const single: { [c: string]: boolean } = Object.create(null);
  const family: { [c: string]: boolean } = Object.create(null);
  Object.keys(mine.full).forEach((n) => {
    if (/^[가-힣]{2}$/.test(n)) single[n.charAt(1)] = true;
    if (/^[가-힣]{3,4}$/.test(n) && LONG_SURNAME.test(n)) family[n.slice(0, 2)] = true;
  });
  const next = (i: number): number => {
    for (let j = i + 1; j < l.length; j++) if (l[j].kind !== 'gap') return j;
    return -1;
  };
  const prev = (i: number): number => {
    for (let j = i - 1; j >= 0; j--) if (l[j].kind !== 'gap') return j;
    return -1;
  };
  const starts = (x: string): boolean => heads.some((g) => x.indexOf(g) === 0 && (PLAIN[g] ? called(g, x.slice(g.length)) : !DERIVED.test(x.slice(g.length))));
  const person = (t: ICaToken | undefined): boolean => !!t && (t.kind === 'stu' || !!t.name);
  l.forEach((t, i) => {
    if (t.kind !== 'ok') return;
    const x = t.t;
    const p = l[prev(i)];
    const q = l[next(i)];
    const right = i > 0 && l[i - 1].kind !== 'gap';
    // 이름 바로 뒤에 붙은 토씨
    if (right && person(l[i - 1]) && PART.test(x)) return;
    const n = bare(x);
    const low = n.toLowerCase();
    const name = (kind: 'cut' | 'maybe'): void => void Object.assign(t, { kind, name: true });
    if (longNames.some((y) => low.indexOf(y) >= 0)) return name('cut');
    // '1반미르', '2학년노을이랑', '우리반노을도'
    const glued = /^(?:.*?\d(?:학년|반의?|번째?)|(?:저희|우리|옆|과중|일반|직업)반|친구|학생|전학생|반장)([가-힣]{2,})$/.exec(x);
    if (glued && (starts(glued[1]) || stems(glued[1]).some((y) => mine.given[y] || (rest.given[y] && !COMMON[y])))) return name('maybe');
    // 성을 띄어 쓴 이름('이 솔이랑', '박 지원인데요')
    if (p && p.kind === 'ok' && p.t.length <= 2 && l[i - 1].kind === 'gap' && !(prev(i) > 0 && l[prev(i) - 1].kind !== 'gap')) {
      const hit = [1, 2, 3].some((k) => x.length >= k && (mine.full[p.t + x.slice(0, k)] || rest.full[p.t + x.slice(0, k)]) && (k > 1 || !DERIVED.test(x.slice(k))));
      if (hit) {
        Object.assign(p, { kind: 'maybe', name: true });
        return name('maybe');
      }
    }
    // 외자 이름을 '준이', '솔이는'으로 부른 것
    const one = /^([가-힣])이(.*)$/.exec(x);
    if (one && solo[one[1]] && !COMMON[x] && !PLAIN[x] && (PART.test(one[2]) || SPOKEN.test(one[2]))) return name('maybe');
    const listed = (j: number): boolean => /^\s*[,·/+&]\s*$/.test((l[j] || { t: '' }).t);
    if (single[x] && ((person(p) && i > 1 && listed(i - 1)) || (person(q) && listed(i + 1)))) return name('maybe');
    if (family[x.slice(0, 2)] && SHORT.test(x.slice(2))) return name('maybe');
    // '우주로 해 주세요', '보람이요'(보통 낱말 같은 이름)
    if ([2, 3].some((k) => x.length > k && mine.given[x.slice(0, k)] && LOOSE.test(x.slice(k)))) return name('maybe');
    if (DIGIT.test(x)) {
      // '3학년3반으로'처럼 이어 적은 것까지 하나씩 떼어 본다
      // 성적이나 번호를 적은 자리('평균 85인데', '내신 2.5,3반으로')와 소수, 스물 넘는 수가 앞에 온 목록은 반 번호가 아니다
      const marked = !!p && l[prev(i)].t === p.t && MARKS.test(p.t);
      const first = Number((/\d+/.exec(x) || ['0'])[0]);
      const people = /^\d{1,2}(?:[,·~]\d{1,2})*(?:명|인|일(?!등|거|걸|것|듯|지|까(?!지)|텐|때))/.test(x);
      if (
        // '내신 3인 류미르', '85인 학생'은 등급이나 점수다. 몇 인인지 적은 것('3인 이상')만 보낸다
        (/\d인$/.test(x) && !(q && q.kind !== 'stu' && /^(?:이상|이하|이내|미만|정도|내외|기준|씩|넘|초과|까지|모둠|같은|다른|한|배정|분리|분반|각각|모두|전원|이|으로|$)/.test(q.t))) ||
        // '평균 70안되는', '85건데'
        (/^\d+(?:안|건|쌍)/.test(x) && (marked || first > 12)) ||
        (marked && /^\d+번째/.test(x)) ||
        (/^\d+개$/.test(x) && !!q && /^(?:틀|맞)/.test(q.t)) ||
        // '내신 2,3반으로'의 앞 숫자는 등급일 수 있다
        (marked && /^\d{1,2}(?:[,.]\d{1,2})+/.test(x)) ||
        (people && first > 40) ||
        // '85일 거예요', '3일 때'의 '일'은 날이 아니다
        (/^\d+일$/.test(x) && (first > 31 || (!!q && /^(?:거|것|걸|겁|듯|때|텐|수도)/.test(q.t)))) ||
        (/^\d+[,.:·~]\d/.test(x) && !/^1:1/.test(x) && ((first > 20 && !people) || /^\d+\.\d+(?![\d,.·~]*반)/.test(x) || /^\d+\.\d+,/.test(x)))
      ) {
        t.kind = 'cut';
        return;
      }
      let left = x;
      for (let m = NUMBER.exec(left); m; m = NUMBER.exec(left)) left = left.slice(m[0].length).replace(/^(?:이랑|하고|이나|에서|과|와|이|으로|은|을)(?=\d)/, '');
      if (!DIGIT.test(left)) return;
      // '3 반', '1, 2반', '3에서 5반', '1 또는 2반'의 앞 숫자. 성적을 적은 자리의 숫자는 아니다
      let j = i;
      while (j >= 0 && /^(?:\d{1,2}(?:[,·~]\d{1,2})*(?:이나|에서|부터|하고|이랑|과|와)?|또는|혹은|아니면)$/.test(l[j].t) && next(j) === j + 2 && /^\s*(?:[,~·/-]|[-=]>|→)?\s*$/.test(l[j + 1].t)) {
        const [a, b] = [l[j], l[j + 2]];
        const alone = /\d$/.test(a.t) && !/\S/.test(l[j + 1].t);
        if (alone && !/^(?:또는|혹은|아니면)/.test(b.t) && !COUNTED.test(b.t)) break;
        j = next(j);
        if (alone && COUNTED.test(b.t)) break;
      }
      // '3번 반'(1반 3번처럼 반과 번호를 적은 것은 아님)
      const beside = i + 2 < l.length && next(i) === i + 2 && /^\s+$/.test(l[i + 1].t);
      const nth = beside && first <= 12 && /^\d{1,2}번$/.test(x) && !!q && COUNTED.test(q.t) && /^반/.test(q.t) && !(p && /반(?:의|에서|에)?$/.test(p.t));
      const fine = nth || (j > i && (COUNTED.test(l[j].t) || /^\d{1,2}(?:반|명|순위)/.test(l[j].t)) && first <= (/^(?:\d{1,2})?명/.test(l[j].t) ? 40 : 20) && !(p && MARKS.test(p.t) && !(/[~·-]/.test(l[i + 1].t) && j === next(i))));
      // '3번 싸웠어요'처럼 몇 번인지 적은 것
      const times = beside && /^\d번(?:이나)?$/.test(x) && !!q && /^(?:싸[우웠워]|다투|다퉜|다퉈|다툰|말다툼|말싸움|넘게|이상(?!하|해|한)|부탁했|얘기했|말했|전화[했하])/.test(q.t) && !(p && /반(?:의|에서|에)?$/.test(p.t));
      if (!fine && !times) t.kind = 'cut';
      return;
    }
    if (RANKED.test(x) || (/^[일이삼사오육칠팔구]?십[일이삼사오육칠팔구]?$/.test(x) && !!q && /^[점등]/.test(q.t))) {
      t.kind = 'cut';
      return;
    }
    if (/^피해/.test(n)) {
      // '3반을 피해 배정', '피해 주세요'는 피하라는 말이고, '피해 학생', '피해를 입어서'는 학교폭력 이야기일 수 있다
      const to = !!p && /(?:에게|한테|께)$/.test(p.t);
      const place = !!p && p.kind === 'ok' && /(?:반|곳|쪽|자리|층)(?:을|은|만|이|도)?$/.test(p.t);
      // '권솔길을 피해 다른 반으로'
      const from = l[/^(?:을|를|은|는)$/.test(p ? p.t : '') ? prev(prev(i)) : prev(i)];
      const away = !!from && from.kind === 'stu' && !!q && /^(?:다른|딴|배정|배치|보내|옮|넣|다니|다녀|\d{1,2}반)/.test(q.t);
      const ask = /^(?:주세|주시|주십|주셨|주셔|주실|주길|주면|주기|줘|줬|줄수|줄|달라|달래|달라고)/;
      const fine = !to && !/^피해(?:자|학생|를|가(?!게|도록|면)|의|아동|측|사실|신고|경험|받|입|당|본|주는|주고)/.test(n) && (/^피해(?:라|로|이.*|였.*)?$/.test(n) ? place || away || (!!q && ask.test(q.t)) : true);
      if (!fine) t.kind = 'cut';
      return;
    }
    if (n === '별거' && q && /^(?:아니|아닌|없|있)/.test(q.t)) return;
    if (SENSITIVE.test(n) || SENSITIVE_WORD.test(n)) {
      t.kind = 'cut';
      return;
    }
    if (q && PAIRED.some(([a, b]) => a.test(n) && b.test(q.t))) {
      t.kind = 'cut';
      if (!/^(?:때문|받|내|심|커)/.test(q.t)) q.kind = 'cut';
      return;
    }
    // 앞의 학생과 '이랑'·쉼표로 이어졌거나, 뒤에 학생이나 부르는 말이 오면 이름이 올 자리다
    if (x === '나은' && ((p && /^(?:더|좀|조금|훨씬|제일|가장)$|[이가]$/.test(p.t)) || (q && /^(?:것|거|듯|쪽|편|지|반|데)/.test(q.t)))) return;
    const link = i > 1 && l[i - 1].kind === 'gap' && !!p && ((person(p) && /[,·/]/.test(l[i - 1].t)) || (p.kind === 'ok' && person(l[prev(i) - 1]) && JOIN.test(p.t)));
    const title = !!q && next(i) > i + 1 && TITLE.test(q.t);
    const lead = !!q && next(i) > i + 1 && person(q) && (JOIN.test(x) || /[,·/]/.test(l[i + 1].t));
    const near = link || lead || title;
    const parts = stems(x);
    const titled = /^([가-힣]{2,4}?)(?:쌤|샘|선생|학생|군)/.exec(x);
    const ordinary = !!COMMON[x] || !!PLAIN[x];
    if (
      // 이 배정 학생의 이름과 같은 보통 낱말('모두'), 성을 띄어 쓴 이름, 이름으로 시작하는 말
      (!!titled && !COMMON[titled[1]] && !!(mine.given[titled[1]] || rest.given[titled[1]])) ||
      parts.some((y) => mine.given[y]) ||
      (!ordinary && starts(x)) ||
      parts.some((y) => rest.given[y] && !COMMON[y] && (near || !PLAIN[y] || called(y, x.slice(y.length)))) ||
      (!ordinary && parts.some((y) => y.length === 2 && (mine.full[y] || rest.full[y]))) ||
      looksName(x, near, title)
    ) {
      Object.assign(t, { kind: 'maybe', name: true });
      // 띄어 쓴 성도 함께 가린다('안 지훈이')
      if (p && p.kind === 'ok' && p.t.length === 1 && SURNAMES.indexOf(p.t) >= 0 && !GIVEN[x.slice(1, 3)] && !(prev(i) > 0 && l[prev(i) - 1].kind !== 'gap')) Object.assign(p, { kind: 'maybe', name: true });
    }
  });
  return l;
}
/** 이름으로 보이는 말을 뺐거나 담당자가 더 지운 문장의 학생: 뜻이 바뀌었을 수 있어 다시 확인한다 */
export function oddNow(m: ICaMasked, off: CaOff): ICaMasked['odd'] {
  const odd: ICaMasked['odd'] = {};
  m.lines.forEach((line, i) => {
    let here: number[] = [];
    let gone = false;
    let why = false;
    const close = (): void => {
      // 민감한 까닭을 뺐는데 학생이 셋 이상이면 누구와 누구 이야기인지 달라질 수 있다
      if (gone || (why && (here.filter((n, k) => here.indexOf(n) === k).length || m.who.length) > 2)) (here.length ? here : m.who.map((w) => w.n)).forEach((n) => (odd[n] = true));
      here = [];
      gone = false;
      why = false;
    };
    line.forEach((t, j) => {
      if (t.kind === 'stu') here.push(t.n!);
      if ((t.name && hiddenAt(t, off[`${i}-${j}`])) || (t.kind !== 'cut' && t.kind !== 'maybe' && hiddenAt(t, off[`${i}-${j}`]))) gone = true;
      if (t.kind === 'cut' && !t.name) {
        // 피하라는 말, 반 번호, 붙여 쓴 부탁('학폭분리')일 수 있는 것을 뺐으면 뜻이 뒤집힐 수 있다
        if (/^피해|\d반|분리|떼|붙|따로|같은|같이|함께|갈라|나눠|옮|바꿔/.test(t.t)) gone = true;
        // '류미르는 3, 권솔길은 5반으로', '2-5만 아니면'처럼 숫자만 적은 부탁(점수를 적은 자리는 아님)
        const n = /^(\d{1,2})(?:[,·~]\d{1,2})*(?:에서\d+)?(번)?(?:에|에는|에서|이|은|만|도|으?로|이나|이랑)?$/.exec(t.t);
        const [a, b] = [line[j - 2], line[j + 2]];
        if (n && Number(n[1]) <= 20 && !(a && MARKS.test(a.t)) && (!n[2] || (!!b && /^(?:말고|빼고|아니)/.test(b.t))) && !(b && /^(?:점|등|급|위|번)/.test(b.t))) gone = true;
        if (!DIGIT.test(t.t)) why = true;
        else if (line[j + 2] && (COUNTED.test(line[j + 2].t) || /^\d{1,2}(?:[,·~]\d{1,2})*(?:$|반|순위|명)/.test(line[j + 2].t))) gone = true;
      }
      if (t.kind === 'gap' && /[.!?]/.test(t.t)) close();
    });
    close();
  });
  return odd;
}
/** 학생 번호 말고 부탁하는 말이 남아 있는지(없으면 AI가 할 일을 알 수 없다) */
export const hasAsk = (m: ICaMasked, off: CaOff = {}): boolean =>
  m.lines.some((l, i) =>
    l.some((t, j) => {
      if (hiddenAt(t, off[`${i}-${j}`])) return false;
      const [a, b] = [l[j - 1], l[j + 1]];
      // '류미르 ↔ 권솔길'
      if (t.kind === 'gap') return /↔|<-+>|→|->|⇄/.test(t.t) && !!a && !!b && b.kind === 'stu';
      if (t.kind === 'stu') return false;
      if (/^[xX]$/.test(t.t) || /^(?:같이|함께|분리|따로|떼|붙)/.test(t.t)) return true;
      if (!HANGUL.test(t.t) && !DIGIT.test(t.t)) return false;
      // 이름에 붙은 토씨, '학생', 이름 앞의 지금 반('1반 류미르')은 부탁이 아니다
      if (/^학생/.test(t.t) || (!!a && a.kind !== 'gap' && PART.test(t.t))) return false;
      return !(/^\d{1,2}반의?$/.test(t.t) && !!l[j + 2] && l[j + 2].kind === 'stu');
    })
  );
/** 실제로 보내는 글 */
export function sentText(m: ICaMasked, off: CaOff = {}): string {
  return m.lines
    .map((l, i) => {
      let out = '';
      l.forEach((t, j) => {
        const cut = hiddenAt(t, off[`${i}-${j}`]);
        const add = cut ? GONE : t.kind === 'stu' ? `학생${t.n}` : t.t;
        // 번호 바로 뒤에 숫자나 다른 번호가 붙지 않게(학생1 2반이 학생12반이 되지 않게)
        out += `${/학생\d+$/.test(out) && /^(?:\d|학생)/.test(add) ? ' ' : ''}${cut ? ` ${add} ` : add}`;
      });
      return out
        .replace(/\s+/g, ' ')
        .replace(/\(뺌\)(?:[\s,·/]*\(뺌\))+/g, GONE)
        .replace(/\s+([.,!?])/g, '$1')
        .replace(/([,.!?])(?:\s*[,.])+/g, '$1')
        .replace(/\(\s*\)/g, '')
        .trim();
    })
    .filter((l) => /학생\d|[가-힣]/.test(l))
    .join('\n');
}
