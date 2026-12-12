import assert from "node:assert/strict";
import test from "node:test";
import { MetricGridSlide } from "pptx-ui/components";
import { component, listComponents, plan, readGuide, search } from "pptx-ui/guide";
import { templates } from "../examples/gallery/templates.ts";
import { componentExamples } from "../website/scripts/component-examples.ts";

test("installed reference covers every checked example and only links to installed components", async () => {
  const catalog = listComponents();
  assert.equal(catalog.total, Object.keys(componentExamples).length);
  assert.deepEqual(catalog.components.map((entry) => entry.name).sort(), Object.keys(componentExamples).sort());
  const full = listComponents("full");
  assert.deepEqual(JSON.parse(JSON.stringify(full)), full);
  assert.ok(!JSON.stringify(full).includes(process.cwd()));
  for (const entry of catalog.components) {
    assert.equal(entry.props, undefined);
    const detail = component(entry.name);
    assert.deepEqual(
      detail.required,
      Object.keys(detail.props).filter((key) => detail.props[key].required),
    );
    assert.equal(detail.example, componentExamples[entry.name][1]);
    assert.ok(detail.import.includes(entry.name));
    assert.ok(detail.exportBehavior);
    assert.equal(detail.source, undefined);
    assert.equal(component(entry.name, "full").source, await readGuide("components", entry.name));
    for (const name of detail.alternatives) {
      assert.notEqual(name, entry.name);
      assert.equal(component(name, "brief").name, name);
    }
  }
});

test("compact references expose prop types, budgets and native behavior without sharing cached results", () => {
  const kpi = component("  kPI ");
  assert.deepEqual(kpi.required, ["label", "value"]);
  assert.equal(kpi.props.value.type, "string | number");
  assert.ok(kpi.alternatives.includes("MetricGridSlide"));
  kpi.props.value.type = "changed";
  kpi.required.length = 0;
  kpi.budget.trend.min = -1;
  assert.equal(component("Kpi").props.value.type, "string | number");
  assert.deepEqual(component("Kpi").required, ["label", "value"]);
  assert.deepEqual(component("Kpi").budget.trend, { min: 2, max: 32 });
  assert.deepEqual(component("Split").budget.children, { min: 2, max: 2 });
  assert.match(component("Split").constraints.join(" "), /two elements/);
  assert.match(component("Chart").exportBehavior, /editable PowerPoint chart/);
  assert.match(component("Connector").exportBehavior, /linked/);
  assert.match(component("WaterfallChart").exportBehavior, /geometry/);
  assert.match(component("MetricGridSlide", "full").props.overBudget.typeDescription, /split/);
  assert.deepEqual(component("Text").budget, {});
});

test("published metric-grid limits match the live pattern at each boundary", () => {
  const { budget } = component("MetricGridSlide");
  const metrics = Array.from({ length: budget.metrics.max + 1 }, (_, i) => ({
    id: "m" + i,
    label: "Metric",
    value: String(i),
  }));
  const valid = {
    id: "grid",
    eyebrow: "Progress",
    title: "x".repeat(budget.title.maxCharacters),
    description: "y".repeat(budget.description.maxCharacters),
    metrics: metrics.slice(0, budget.metrics.max),
  };
  assert.doesNotThrow(() => MetricGridSlide(valid));
  assert.doesNotThrow(() => MetricGridSlide({ ...valid, metrics: metrics.slice(0, budget.metrics.min) }));
  assert.throws(() => MetricGridSlide({ ...valid, metrics: metrics.slice(0, budget.metrics.min - 1) }), /budget/);
  assert.throws(() => MetricGridSlide({ ...valid, metrics }), /budget/);
  for (const key of ["title", "description"]) {
    assert.throws(() => MetricGridSlide({ ...valid, [key]: valid[key] + "x" }), /budget/);
    assert.throws(() => MetricGridSlide({ ...valid, [key]: "a ".repeat(budget[key].maxWords + 1) }), /budget/);
  }
});

test("discovery prioritizes exact names, intent, acronyms and small typos across resources", () => {
  const names = (query, limit) => search(query, limit).results.map((hit) => hit.name);
  assert.deepEqual(names("KPIChart", 2), ["Chart", "Kpi"]);
  assert.deepEqual(names("show revenue growth over time", 3).sort(), ["Chart", "Kpi", "WaterfallChart"]);
  for (const [query, name] of Object.entries({
    "Gantt chart": "Gantt",
    "sales funnel chart": "Funnel",
    "a slide with KPIs": "Kpi",
    "Team hierarchy": "OrgChart",
    MetricGridSlide: "MetricGridSlide",
    "Compare pricing plans": "ComparisonTable",
    "project schedule": "Gantt",
    timline: "Timeline",
    Chrat: "Chart",
    "investor pitch deck": "venture",
    typography: "typography",
    "midnight-theme": "midnight-theme",
  }))
    assert.equal(names(query, 1)[0], name, query);
  assert.equal(search("typography").results[0].kind, "guide");
  assert.equal(search("brand colors").results[0].kind, "theme");
  assert.ok(search("chart", 1).total > 1);
  assert.deepEqual(search("quuxxxyz").results, []);
});

test("planning connects every installed template to actionable, stable component recommendations", () => {
  for (const { slug } of templates) {
    const result = plan(slug);
    assert.deepEqual(plan(slug), result);
    assert.equal(result.template.name, slug);
    assert.equal(result.template.command, "pptx-ui init my-deck --template " + slug);
    assert.ok(result.slides.length >= 3);
    assert.equal(new Set(result.slides.map((slide) => slide.id)).size, result.slides.length);
    for (const slide of result.slides) {
      const reference = component(slide.component);
      assert.deepEqual(slide.budget, reference.budget);
      assert.deepEqual(slide.required, reference.required);
      assert.equal(slide.placement, reference.intent === "slide" ? "Deck" : "Slide");
    }
  }
  assert.equal(plan("startup investor pitch").template.name, "venture");
  const review = plan("quarterly business review");
  assert.equal(review.template.name, "executive");
  assert.ok(review.slides.some((s) => s.component === "MetricGridSlide"));
  assert.ok(!review.slides.some((s) => s.component === "EvidenceGapContributionSlide"));
  assert.ok(plan("project schedule").slides.some((s) => s.component === "Gantt"));
  assert.equal(plan("research methods").template.name, "research");
});

test("invalid discovery input fails explicitly", () => {
  for (const limit of [0, 1.5, 101, NaN]) assert.throws(() => search("chart", limit), RangeError);
  for (const fn of [search, component, plan]) assert.throws(() => fn("  "), TypeError);
  assert.throws(() => component("Kpi", "verbose"), TypeError);
  assert.throws(() => listComponents("verbose"), TypeError);
  assert.throws(() => component("KPIChart"), /Unknown component/);
});
