import * as React from 'react';

/**
 * 처음 화면 인사말 옆의 '구름 송아지'(2.4.40): 학교 상징인 황소에서 가져와 새로 그린 그림.
 * 색 번짐(gradient) 이름이 한 화면에서 겹치지 않게 useId를 붙인다. sleep = 어두운 화면에서는 자는 모습.
 * 빈 화면의 자는 송아지는 같은 그림을 scss(--rs-calf)에 담아 쓴다(만든 자료는 web/fonts/README.md).
 */
export function CloudCalf({ sleep }: { sleep?: boolean }): React.ReactElement {
  const base = React.useId().replace(/:/g, '');
  const id = (k: string): string => `${base}${k}`;
  const u = (k: string): string => `url(#${id(k)})`;
  const openEyes = (
    <>
      <g fill="#3F2D25">
      <ellipse cx="68" cy="87" rx="7" ry="8.5"/>
      <ellipse cx="128" cy="87" rx="7" ry="8.5"/>
      </g>
      <g fill="#fff">
      <circle cx="70.5" cy="83.5" r="2.7"/>
      <circle cx="130.5" cy="83.5" r="2.7"/>
      <circle cx="65.5" cy="90.5" r="1.3"/>
      <circle cx="125.5" cy="90.5" r="1.3"/>
      </g>
    </>
  );
  const sleepEyes = (
    <>
      <g stroke="#4A3428" strokeWidth="4.5" strokeLinecap="round" fill="none">
      <path d="M60 88c4 5 12 5 16 0"/>
      <path d="M120 88c4 5 12 5 16 0"/>
      </g>
      <g fill="none" stroke="#FFE9A8" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round">
      <path d="M166 58h12l-12 14h12"/>
      <path d="M188 32h16l-16 18h16"/>
      </g>
    </>
  );
  return (
    <svg viewBox="0 0 240 200" aria-hidden="true" focusable="false">
      <defs>
      <radialGradient id={id('cf')} cx=".42" cy=".28" r=".85">
      <stop offset="0" stopColor="#E9BE95"/>
      <stop offset=".6" stopColor="#D9A376"/>
      <stop offset="1" stopColor="#C48A5F"/>
      </radialGradient>
      <radialGradient id={id('cm')} cx=".45" cy=".25" r=".9">
      <stop offset="0" stopColor="#FFF6EE"/>
      <stop offset=".7" stopColor="#FFE3D3"/>
      <stop offset="1" stopColor="#F6CDBB"/>
      </radialGradient>
      <radialGradient id={id('cw')} cx=".4" cy=".25" r=".9">
      <stop offset="0" stopColor="#FFFFFF"/>
      <stop offset=".65" stopColor="#FFFDF8"/>
      <stop offset="1" stopColor="#F1E6DA"/>
      </radialGradient>
      <radialGradient id={id('ch')} cx=".35" cy=".2" r="1">
      <stop offset="0" stopColor="#FFF8E8"/>
      <stop offset="1" stopColor="#EBD3AC"/>
      </radialGradient>
      <linearGradient id={id('cl')} x1="0" y1="0" x2="0" y2="1">
      <stop offset="0" stopColor="var(--rs-calf-1, #ffffff)"/>
      <stop offset="1" stopColor="var(--rs-calf-2, #e3f0fc)"/>
      </linearGradient>
      </defs>
      <path d="M118 100c40-6 74 14 78 52 1 16-8 32-24 32H92c-16 0-10-78 26-84z" fill={u('cf')}/>
      <path d="M160 107c16 4 28 16 33 32-13 9-33 3-37-9-2-8-1-18 4-23z" fill="#FFF3E4" opacity=".9"/>
      <path d="M190 134c12 0 17-9 13-19" stroke="#C48A5F" strokeWidth="6" strokeLinecap="round" fill="none"/>
      <path d="M203 118c-9-3-10-14-1-20 9 5 10 17 1 20z" fill="#FFF3E4"/>
      <path d="M46 74C28 62 10 66 8 78c-1 12 18 22 38 16z" fill={u('cf')}/>
      <path d="M42 78c-11-6-22-5-24 1-1 6 11 11 23 9z" fill="#F8C3B4"/>
      <path d="M150 74c18-12 36-8 38 4 1 12-18 22-38 16z" fill={u('cf')}/>
      <path d="M154 78c11-6 22-5 24 1 1 6-11 11-23 9z" fill="#F8C3B4"/>
      <path d="M62 50c-10-6-14-17-9-25 2-4 7-3 8 1 2 8 7 13 15 15z" fill={u('ch')}/>
      <path d="M134 50c10-6 14-17 9-25-2-4-7-3-8 1-2 8-7 13-15 15z" fill={u('ch')}/>
      <path d="M98 36c40 0 58 24 58 58s-22 60-58 60-58-26-58-60 18-58 58-58z" fill={u('cf')}/>
      <path d="M98 36c9 0 14 16 14 40 0 16-5 26-14 26s-14-10-14-26c0-24 5-40 14-40z" fill="#FFF3E4" opacity=".92"/>
      <g fill={u('cw')}>
      <circle cx="82" cy="42" r="12"/>
      <circle cx="114" cy="42" r="12"/>
      <circle cx="98" cy="35" r="15"/>
      <circle cx="90" cy="51" r="10"/>
      <circle cx="106" cy="51" r="10"/>
      </g>
      <ellipse cx="56" cy="104" rx="11" ry="7.5" fill="#F59C8F" opacity=".55"/>
      <ellipse cx="140" cy="104" rx="11" ry="7.5" fill="#F59C8F" opacity=".55"/>
      {sleep ? sleepEyes : openEyes}
      <path d="M98 100c26 0 40 11 40 28s-15 28-40 28-40-11-40-28 14-28 40-28z" fill={u('cm')}/>
      <ellipse cx="85" cy="119" rx="4.2" ry="5.2" fill="#D48E7C"/>
      <ellipse cx="111" cy="119" rx="4.2" ry="5.2" fill="#D48E7C"/>
      <path d="M88 134c3 5 8 5 10 0 2 5 7 5 10 0" stroke="#B87564" strokeWidth="3.4" strokeLinecap="round" strokeLinejoin="round" fill="none"/>
      <path d="M22 196c-14 0-22-9-22-19 0-11 9-19 20-19 2-13 13-21 26-20 8 1 15 5 19 11 6-5 14-7 22-5 8 2 14 7 17 13 5-5 12-7 19-6 7 1 12 4 16 9 5-9 15-14 26-13 13 1 23 10 25 22 4-4 10-6 17-5 13 1 23 9 25 19 4 9-3 14-13 14z" fill={u('cl')}/>
      <g>
      <path d="M58 148c0-8 6-13 14-13s14 5 14 13v7c0 7-6 11-14 11s-14-4-14-11z" fill={u('cf')}/>
      <path d="M58 154c0-2 3-3 14-3s14 1 14 3c0 8-6 12-14 12s-14-4-14-12z" fill="#7A5644"/>
      <path d="M72 154v11" stroke="#5E4033" strokeWidth="2.4"/>
      <path d="M112 148c0-8 6-13 14-13s14 5 14 13v7c0 7-6 11-14 11s-14-4-14-11z" fill={u('cf')}/>
      <path d="M112 154c0-2 3-3 14-3s14 1 14 3c0 8-6 12-14 12s-14-4-14-12z" fill="#7A5644"/>
      <path d="M126 154v11" stroke="#5E4033" strokeWidth="2.4"/>
      </g>
    </svg>
  );
}

const CLOUD = 'M30 90C10 90 0 78 0 66c0-14 12-24 26-23C30 24 46 12 66 14c12 1 22 7 28 16 8-8 20-11 31-8 14 4 23 15 24 28 4-3 9-4 14-4 16 0 27 11 27 23 0 13-11 21-25 21z';
/** [가운데에서 가로, 세로, 크기, 진하기] */
const CLOUDS: [number, number, number, number][] = [[-750, 70, 1.3, 0.85], [-260, -20, 1.1, 0.7], [250, 60, 0.9, 0.6], [630, 190, 1.5, 0.85], [-900, 420, 1.5, 0.7], [680, 560, 1.2, 0.65], [-630, -30, 0.7, 0.6]];

/** 앱 뒤 하늘(화면에 붙박이라 내용을 밀지 않는다). 어두운 화면은 별과 달 */
export function CloudSky({ night, className }: { night?: boolean; className: string }): React.ReactElement {
  return (
    <div className={className} aria-hidden="true">
      <svg viewBox="-960 0 1920 900" width="1920" height="900" focusable="false">
        {night && Array.from({ length: 46 }, (_, i) => <circle key={i} cx={((i * 397) % 1920) - 960} cy={(i * 173) % 520} r={1 + (i % 3) * 0.7} fill="#FFF3C4" opacity={0.35 + (i % 4) * 0.15} />)}
        {night && <path d="M584 66a56 56 0 1 0 62 74 48 48 0 1 1-62-74z" fill="#FFE9A8" />}
        {CLOUDS.map(([x, y, s, o]) => (
          <path key={x} d={CLOUD} transform={`translate(${x} ${y}) scale(${s})`} opacity={o} fill="var(--rs-cloud)" />
        ))}
      </svg>
    </div>
  );
}

const PUFFS = [[[-10, 70, 29], [23, 68, 25], [51, 72, 37], [93, 73, 24], [120, 68, 22], [145, 70, 39], [189, 71, 23], [215, 66, 38], [258, 70, 33], [295, 73, 27], [326, 71, 30], [360, 70, 22], [385, 71, 30], [419, 70, 27], [450, 69, 31], [485, 69, 24], [512, 68, 43], [561, 71, 38], [604, 71, 27], [635, 70, 37], [677, 66, 24], [704, 74, 31], [739, 70, 31], [774, 71, 38], [817, 68, 35], [857, 70, 41], [904, 67, 35], [944, 71, 27], [975, 70, 31], [1010, 73, 23], [1036, 67, 23], [1062, 70, 42], [1110, 66, 38]],
  [[-10, 87, 31], [25, 89, 20], [48, 86, 18], [68, 85, 22], [93, 90, 24], [120, 86, 27], [151, 84, 26], [180, 87, 22], [205, 92, 19], [226, 88, 23], [252, 91, 23], [278, 90, 26], [307, 85, 25], [335, 92, 16], [353, 91, 27], [384, 87, 25], [412, 87, 16], [430, 87, 25], [458, 86, 20], [481, 88, 18], [501, 85, 22], [526, 90, 25], [554, 86, 24], [581, 87, 21], [605, 87, 16], [623, 85, 17], [642, 87, 21], [666, 88, 27], [697, 85, 19], [718, 86, 22], [743, 91, 22], [768, 92, 17], [787, 90, 17], [806, 92, 20], [829, 89, 31], [864, 92, 26], [893, 84, 19], [914, 86, 25], [942, 85, 22], [967, 89, 22], [992, 86, 30], [1026, 92, 31], [1061, 86, 23], [1087, 89, 30]]];

/** 인사말 칸 아래쪽 뭉게구름 */
export function CloudBank({ className }: { className: string }): React.ReactElement {
  return (
    <div className={className} aria-hidden="true">
      <svg viewBox="0 0 1100 92" preserveAspectRatio="xMidYMax slice" focusable="false">
        {PUFFS.map((row, i) => (
          <g key={i} fill="var(--rs-bank)" opacity={i ? 1 : 0.45}>
            {row.map(([x, y, r]) => (
              <circle key={x} cx={x} cy={y} r={r} />
            ))}
          </g>
        ))}
      </svg>
    </div>
  );
}
