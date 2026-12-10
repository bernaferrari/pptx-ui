// First-strong-character direction detection (Unicode bidi rule P2/P3), enough
// to choose paragraph direction for Arabic, Hebrew and other RTL scripts.
const STRONG_RTL =
  /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Adlam}]/u;
const STRONG_LTR = /\p{L}/u;

export type TextDirection = "ltr" | "rtl";

/** The paragraph direction implied by the first strong letter of `text`. */
export function textDirection(text: string): TextDirection {
  for (const character of text) {
    if (STRONG_RTL.test(character)) return "rtl";
    if (STRONG_LTR.test(character)) return "ltr";
  }
  return "ltr";
}
