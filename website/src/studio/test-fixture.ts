import { PPTX_UI_ELEMENT, toDeckSpec, type PrimitiveType, type RawChild, type RawElement } from "@pptx-ui/core";

function element(
  type: PrimitiveType,
  id: string,
  children: readonly RawChild[] = [],
  props: Readonly<Record<string, unknown>> = {},
): RawElement {
  return Object.freeze({
    $$typeof: PPTX_UI_ELEMENT,
    type,
    props: Object.freeze({ id, ...props }),
    children: Object.freeze([...children]),
  });
}

export function studioMetricGridBudgetDocument() {
  return toDeckSpec(
    element("deck", "deck", [
      element(
        "slide",
        "slide-one",
        [
          element(
            "box",
            "slide-one--metrics--layout-wide",
            [
              element("box", "slide-one--metric-revenue", [
                element("text", "slide-one--metric-revenue--value", ["$4.2M"], { role: "display" }),
              ]),
            ],
            { role: "pptx-ui.pattern/metric-grid@1" },
          ),
        ],
        { title: "A budget-breaking grid" },
      ),
    ]),
    { source: "website-test" },
  );
}

export function studioTestDocument() {
  return toDeckSpec(
    element("deck", "deck", [
      element(
        "slide",
        "slide-one",
        [
          element("box", "slide-one--header", [
            element("text", "slide-one--header--eyebrow", ["QUARTERLY REVIEW"], { role: "label" }),
            element("text", "slide-one--header--title", ["A semantic first slide"], { role: "title" }),
          ]),
          element("box", "slide-one--metrics", [
            element("box", "slide-one--metric-revenue", [
              element("text", "slide-one--metric-revenue--value", ["$4.2M"], { role: "display" }),
              element("text", "slide-one--metric-revenue--label", ["Revenue"], { role: "heading" }),
            ]),
          ]),
        ],
        { title: "Authored fallback" },
      ),
      element("slide", "slide-two", [element("text", "slide-two--title", ["Second slide"], { role: "title" })]),
    ]),
    { source: "website-test" },
  );
}
