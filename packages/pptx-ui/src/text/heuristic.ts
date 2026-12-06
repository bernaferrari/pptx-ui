import { BaseTextMeasurer } from "./base.js";
import { graphemes, type FontMeasureStyle } from "./wrap.js";

export class HeuristicTextMeasurer extends BaseTextMeasurer {
  readonly name = "heuristic";

  constructor() {
    super();
  }

  protected readonly measureWidth = (text: string, style: FontMeasureStyle): number => {
    let units = 0;
    const characters = graphemes(text);
    for (const character of characters) {
      if (/\s/u.test(character)) units += 0.28;
      else if (
        /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Extended_Pictographic}]/u.test(
          character,
        )
      )
        units += 1;
      else if (/[MW@#%&]/u.test(character)) units += 0.88;
      else if (/[ilI1.,:;'!|]/u.test(character)) units += 0.28;
      else if (/[A-Z0-9]/u.test(character)) units += 0.62;
      else units += 0.52;
    }
    const weightAdjustment = style.fontWeight >= 700 ? 1.025 : style.fontWeight >= 600 ? 1.012 : 1;
    const spacing = Math.max(0, characters.length - 1) * style.letterSpacing;
    return (units * style.fontSize * weightAdjustment + spacing) * style.horizontalSafety;
  };
}
