/** 글 칸 '기호' 버튼(Word의 Ω 기호처럼): 자주 쓰는 기호와 종류별 기타 기호 */
export const WP_SYMBOLS_FREQ: string[] = '※ ○ ● ◎ ◇ ◆ □ ■ △ ▲ ▽ ▼ ☆ ★ ▶ ◀ → ← ↑ ↓ ⇒ ✓ ✔ · ① ② ③ ④ ⑤ ㉠ ㉡ ㉢ ~ ℃ % ㎝'.split(' ');

export const WP_SYMBOL_GROUPS: { name: string; chars: string[] }[] = [
  { name: '도형', chars: '○ ● ◎ ◇ ◆ □ ■ △ ▲ ▽ ▼ ◁ ◀ ▷ ▶ ☆ ★ ♤ ♠ ♡ ♥ ♧ ♣ ⊙ ◈ ▣ ◐ ◑ ▒ ▤ ▥ ▨ ▧ ▦ ▩ ♨ ☏ ☎ ☜ ☞ ¶ † ‡ ♪ ♬'.split(' ') },
  { name: '화살표', chars: '→ ← ↑ ↓ ↔ ↕ ↗ ↙ ↖ ↘ ⇒ ⇔ ⇐ ⇑ ⇓ ➔ ➜ ➡ ⬅ ⬆ ⬇ ↺ ↻'.split(' ') },
  { name: '원문자', chars: '① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩ ⑪ ⑫ ⑬ ⑭ ⑮ ㉠ ㉡ ㉢ ㉣ ㉤ ㉥ ㉦ ㉧ ㉨ ㉩ ㉮ ㉯ ㉰ ㉱ ㉲ ㉳ ㉴ ㉵ ㉶ ㉷ ⓐ ⓑ ⓒ ⓓ ⓔ ⑴ ⑵ ⑶ ⑷ ⑸ ㈀ ㈁ ㈂ ㈎ ㈏ ㈐'.split(' ') },
  { name: '숫자·로마자', chars: 'Ⅰ Ⅱ Ⅲ Ⅳ Ⅴ Ⅵ Ⅶ Ⅷ Ⅸ Ⅹ ⅰ ⅱ ⅲ ⅳ ⅴ ¹ ² ³ ⁴ ⁿ ₁ ₂ ₃ ₄ ½ ⅓ ⅔ ¼ ¾'.split(' ') },
  { name: '단위', chars: '℃ ℉ ° ′ ″ ㎜ ㎝ ㎞ ㎡ ㎢ ㎥ ㎖ ㎗ ℓ ㎘ ㎎ ㎏ ㎐ ㎑ ㎒ ㎓ ㏈ ㎾ ㎽ Ω ㏀ ㏁ ㎳ ㎲ ㎧ ㎨ ㏂ ㏘ ₩ $ € ¥ £ ¢ ‰ № ㏇ ™ © ®'.split(' ') },
  { name: '수학', chars: '± × ÷ ≠ ≒ ≈ ≡ ≤ ≥ ≪ ≫ ∞ ∴ ∵ √ ∛ ∠ ⊥ ∥ ⌒ ∂ ∇ ∫ ∬ ∮ ∑ ∏ ∈ ∋ ⊂ ⊃ ⊆ ⊇ ∪ ∩ ∧ ∨ ¬ ∀ ∃ ∝ ∽'.split(' ') },
  { name: '그리스 문자', chars: 'α β γ δ ε ζ η θ ι κ λ μ ν ξ ο π ρ σ τ υ φ χ ψ ω Α Β Γ Δ Ε Θ Λ Π Σ Φ Ψ Ω'.split(' ') },
  { name: '괄호·문장부호', chars: '「 」 『 』 【 】 〔 〕 〈 〉 《 》 ‘ ’ “ ” · ‥ … ¨ 〃 ― ∼ ˇ ˘ ˚ ¿ ¡ § ‡ ♂ ♀ ✓ ✔ ✗ ✘ ☑ ☐ ☒'.split(' ') }
];

const KEY = 'rs.wp.recentSymbols';
/** 최근에 넣은 기호(이 브라우저에만, 최대 12개) */
export function recentSymbols(): string[] {
  try {
    const v = JSON.parse(window.localStorage.getItem(KEY) || '[]');
    return Array.isArray(v) ? v.filter((x) => typeof x === 'string' && x.length <= 4).slice(0, 12) : [];
  } catch {
    return [];
  }
}
export function rememberSymbol(ch: string): void {
  try {
    window.localStorage.setItem(KEY, JSON.stringify([ch].concat(recentSymbols().filter((x) => x !== ch)).slice(0, 12)));
  } catch {
    /* 저장 못 해도 넣기는 된다 */
  }
}
