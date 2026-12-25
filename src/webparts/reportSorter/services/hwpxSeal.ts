/**
 * 한글 문서(hwpx)의 (인) 자리에 직인 그림을 얹는다(사용자 요청 2026-12-25). 질병·출석인정 신고서와 봉사활동 관리대장이 함께 쓴다.
 * 그림은 글자 앞에 떠 있는 개체로 넣어 줄 높이·쪽 수가 바뀌지 않는다. 같은 그림을 여러 쪽에서 쓰면 파일에는 한 번만 담긴다.
 */
export interface ISealImage {
  /** PNG(base64, 앞의 'data:' 없음) */
  png: string;
  /** 픽셀 크기 */
  w: number;
  h: number;
}

/** 찍히는 크기(긴 쪽, 11mm) */
export const SEAL_SIZE = 3118;
/** 표 칸 안에서는 조금 작게(9.5mm): 칸이 낮아 위아래 테두리에 걸리지 않게 */
export const SEAL_IN_CELL = 2700;
const SEAL_ID = 'seal1';
export const SEAL_FILE = `BinData/${SEAL_ID}.png`;

/** 글자 폭(글자 크기 1000 기준): 한글 1000, 빈칸 500, 괄호·쌍점 320, 영문·숫자 560. 받은 양식의 한글 미리보기와 맞춰 봄 */
export const textWidth = (t: string): number => t.split('').reduce((a, c) => a + (c === ' ' ? 500 : /[():.,·]/.test(c) ? 320 : /[!-~]/.test(c) ? 560 : 1000), 0);

/** 음수는 부호 없는 32비트로 적는다(한글이 쓰는 방식) */
const u32 = (n: number): number => (n < 0 ? 4294967296 + Math.round(n) : Math.round(n));

/**
 * 줄 끝의 (인) 위에 얹을 그림. text = 그 줄의 글, size = 글자 크기(10pt = 1000).
 * 가운데 정렬 줄이면 줄 가운데에서, 오른쪽 정렬 줄이면 오른쪽 끝에서 잰다
 */
export function sealPic(seal: ISealImage, o: { text: string; size: number; align: 'CENTER' | 'RIGHT'; n?: number; max?: number }): string {
  const big = Math.max(seal.w, seal.h, 1);
  const size = Math.min(SEAL_SIZE, o.max || SEAL_SIZE);
  const w = Math.round((size * seal.w) / big);
  const h = Math.round((size * seal.h) / big);
  // 그림 원본 크기(한글은 1픽셀을 75로 센다)
  const ow = seal.w * 75;
  const oh = seal.h * 75;
  const k = o.size / 1000;
  const mark = textWidth('(인)') * k;
  const line = textWidth(o.text.replace(/\s+$/, '')) * k;
  const x = o.align === 'CENTER' ? line / 2 - mark / 2 : Math.max(0, mark / 2 - w / 2);
  const y = o.size / 2 - h / 2;
  const id = 1870000000 + (o.n || 0);
  const m = (tag: string): string => `<hc:${tag} e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>`;
  return (
    `<hp:pic id="${id}" zOrder="${100 + (o.n || 0)}" numberingType="PICTURE" textWrap="IN_FRONT_OF_TEXT" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="${id + 1000000}" reverse="0">` +
    `<hp:offset x="0" y="0"/><hp:orgSz width="${w}" height="${h}"/><hp:curSz width="${w}" height="${h}"/><hp:flip horizontal="0" vertical="0"/>` +
    `<hp:rotationInfo angle="0" centerX="${Math.round(w / 2)}" centerY="${Math.round(h / 2)}" rotateimage="1"/>` +
    `<hp:renderingInfo>${m('transMatrix')}${m('scaMatrix')}${m('rotMatrix')}</hp:renderingInfo>` +
    `<hc:img binaryItemIDRef="${SEAL_ID}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/>` +
    `<hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="${w}" y="0"/><hc:pt2 x="${w}" y="${h}"/><hc:pt3 x="0" y="${h}"/></hp:imgRect>` +
    `<hp:imgClip left="0" right="${ow}" top="0" bottom="${oh}"/><hp:inMargin left="0" right="0" top="0" bottom="0"/><hp:imgDim dimwidth="${ow}" dimheight="${oh}"/><hp:effects/>` +
    `<hp:sz width="${w}" widthRelTo="ABSOLUTE" height="${h}" heightRelTo="ABSOLUTE" protect="0"/>` +
    `<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="0" allowOverlap="1" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="${o.align}" vertOffset="${u32(y)}" horzOffset="${u32(x)}"/>` +
    `<hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:shapeComment>직인</hp:shapeComment></hp:pic>`
  );
}

/** 글을 채운 문단(run 하나)의 글 앞에 그림을 넣는다 */
export const putPic = (para: string, pic: string): string => para.replace(/(<hp:run charPrIDRef="\d+">)(<hp:t>)/, (_, a: string, b: string) => a + pic + b);

/** 목록 파일(content.hpf)에 직인 그림을 적는다 */
export const sealManifest = (hpf: string): string =>
  hpf.indexOf(`id="${SEAL_ID}"`) >= 0 ? hpf : hpf.replace('</opf:manifest>', `<opf:item id="${SEAL_ID}" href="${SEAL_FILE}" media-type="image/png" isEmbeded="1"/></opf:manifest>`);

/** base64 → 바이트 */
export function base64Bytes(b64: string): Uint8Array {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
