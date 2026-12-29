import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const app = readFileSync(new URL("../src/ui/App.tsx", import.meta.url), "utf8");
const css = readFileSync(new URL("../src/ui/style.css", import.meta.url), "utf8");

test("Word canvas precedes the shared right rail in DOM and keyboard order", () => {
  assert.match(app, /className="w-body">\s*<main\s+className="w-canvas-wrap"[\s\S]*?<\/main>\s*\{railOpen && loaded && \(\s*<aside/);
  assert.match(app, /<PanelRight\b/);
  assert.match(app, /aria-expanded=\{railOpen && !!loaded\}/);
  assert.doesNotMatch(app, /左侧栏|PanelLeft/);
  assert.match(app, /<aside[^>]*>\s*<SideRailHandle \/>/);
  assert.match(css, /\.w-rail\s*\{[^}]*width:\s*var\(--db-side-rail-width, 336px\);[^}]*flex: none;/);
  assert.match(css, /\.w-rail\s*\{[^}]*border-left:/);
});

test("Narrow Word view overlays from the right and closes on heading navigation", () => {
  assert.match(css, /\.w-rail\.is-overlay\s*\{[^}]*position:\s*absolute;[^}]*inset:\s*0 0 0 auto;/);
  assert.match(app, /railMedia\.addEventListener\("change", onResize\)/);
  assert.match(app, /\[overlayOpen, setOverlayOpen\] = useState\(false\)/);
  assert.match(app, /handleJumpToHeading\(node, idx\);\s*setOverlayOpen\(false\);/);
});
