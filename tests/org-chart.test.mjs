import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { Deck, Slide } from "@pptx-ui/core/jsx";
import { toPptx } from "pptx-ui";
import { OrgChart } from "pptx-ui/components";

const team = [
  { id: "sam", name: "Sam Patel", role: "Field operations", reportsTo: "maya" },
  { id: "maya", name: "Maya Chen" },
];
const chart = (people) => OrgChart({ id: "team", people });

test("OrgChart resolves managers in any order and exports editable lines and text", async () => {
  const bytes = await toPptx(Deck({ children: Slide({ id: "org", children: chart(team) }) }));
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("ppt/slides/slide1.xml").async("string");
  assert.match(xml, /name="team--edge-1"/u);
  for (const text of ["Field operations", "Sam Patel", "Maya Chen"]) assert.ok(xml.includes(text));
  assert.doesNotMatch(xml, /<p:pic>/u);
});

test("OrgChart identifies broken reporting relationships before layout", () => {
  assert.throws(() => chart([...team, team[0]]), /unique/u);
  assert.throws(() => chart([...team, { id: "alex", name: "Alex" }]), /exactly one/u);
  assert.throws(() => chart([...team, { id: "alex", name: "Alex", reportsTo: "kim" }]), /unknown manager "kim"/u);
  assert.throws(() => chart([...team, { id: "alex", name: "Alex", reportsTo: "alex" }]), /cycle/u);
});
