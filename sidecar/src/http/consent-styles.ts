export const styles = `
:root {
  color-scheme: light dark;
  --ground: #edf2f7;
  --surface: #fff;
  --ink: #132844;
  --muted: #50637a;
  --rail: #153454;
  --line: #d8e1eb;
  --well: #f1f5fa;
  --edge: #adbacb;
  --accent: #1956b9;
  --on-accent: #fff;
  --hover: #e3edf9;
  --selected: #e5efff;
  --warning: #8c4a04;
  --focus: #1868ee;
  --radius: 1.25rem;
  --gutter: 2.25rem;
  scrollbar-color: var(--edge) var(--ground);
  scroll-padding-block: 1rem 13rem;
}
@media (prefers-color-scheme: dark) {
  :root {
    --ground: #0d1521;
    --surface: #182231;
    --ink: #eff5ff;
    --muted: #b7c7dc;
    --rail: #122d49;
    --line: #35455b;
    --well: #101b2a;
    --edge: #586d86;
    --accent: #99c3ff;
    --on-accent: #0b2549;
    --hover: #2a3d56;
    --selected: #223f65;
    --warning: #ffcc82;
    --focus: #b9daff;
  }
}
* { box-sizing: border-box }
[hidden] { display: none !important }
::selection { background: #c3ddff; color: #102948 }
body {
  margin: 0;
  background: var(--ground);
  color: var(--ink);
  font: 1rem/1.45 system-ui, sans-serif;
  overflow-wrap: anywhere;
  accent-color: var(--accent);
}
main { max-width: 74rem; margin: auto; padding: 2.5rem 1.5rem }
main:not(:has(.request)) { max-width: 38rem; margin-top: 10vh }
h1, h2, h3, p, dl, dd, fieldset { margin: 0 }
h1, h2 { font-size: 1.6rem; line-height: 1.2; letter-spacing: -.03em; font-weight: 670 }
h3 { font-size: 1rem; font-weight: 650; line-height: 1.25 }
p { font-size: .9375rem; color: var(--muted) }
h1 + p, h2 + p { margin-top: .55rem }
strong { font-weight: 650 }
svg { width: 1.15rem; height: 1.15rem; flex: none }
code { font: .875rem/1.5 ui-monospace, Menlo, monospace; unicode-bidi: isolate }
.request {
  display: grid;
  grid-template-columns: 21.5rem minmax(0,1fr);
  background: var(--rail);
  border-radius: var(--radius);
  box-shadow: 0 .8rem 2.5rem #0b234414, 0 .125rem .375rem #0b23440d;
}
.request:has(fieldset) { max-width: 55rem; margin-inline: auto }
.identity {
  position: sticky;
  top: 0;
  align-self: start;
  min-width: 0;
  padding: var(--gutter) 1.85rem;
  color: #fff;
  --muted: #cadcf2;
  --focus: #bbdcff;
}
dl { margin: 1.8rem 0 }
dt { display: flex; align-items: center; gap: .55rem; margin-top: 1.25rem; color: #c6ddf7; font-size: .875rem }
dd { margin-top: .3rem; font-weight: 600 }
dd strong { color: #ffdaa3 }
details { margin-top: .25rem; font-size: .875rem }
summary { cursor: pointer; text-decoration: underline; text-underline-offset: .2em }
.section { margin: 0; border-bottom: 1px solid var(--line); min-width: 0 }
.section:last-of-type { border-bottom: 0 }
.section > summary {
  display: grid;
  grid-template-columns: auto minmax(0,1fr) auto;
  align-items: center;
  gap: .2rem .65rem;
  padding: .85rem 0;
  list-style: none;
  text-decoration: none;
  font-size: 1rem;
}
.section > summary::-webkit-details-marker { display: none }
.section > summary svg { color: var(--muted) }
.section[open] > summary svg { transform: rotate(90deg) }
.section > summary:hover, .section[open] > summary { color: var(--accent) }
.preview { grid-column: 2 / -1; font-size: .875rem; color: var(--muted) }
.section[open] .preview { display: none }
.tally { font-size: .875rem; font-variant-numeric: tabular-nums; color: var(--muted) }
.section:has(.choices input:checked:not([value=none])) .tally { color: var(--accent); font-weight: 600 }
.scopes { margin-top: .45rem; color: var(--muted); font-weight: 400 }
.scopes summary { width: fit-content; padding-block: .15rem; color: var(--accent); line-height: 1.5 }
.scopes code { font-size: .8125rem }
aside { display: flex; gap: .6rem; color: #ffe2b4; background: #38261366; padding: 1rem; border-radius: .7rem; font-size: .875rem }
aside svg { margin-top: .1rem }
aside strong { display: block; margin-bottom: .25rem }
.identity .limits { margin-top: 1.5rem; padding-top: 1.25rem; border-top: 1px solid #ffffff38; font-size: .875rem }
form .processing-note { margin-bottom: 1rem; padding: .75rem; color: var(--ink); border: 1px solid currentColor; border-radius: .5rem; }
.processing-note p + p { margin-top: .5rem }
#read-warning { font-size: .875rem; overflow-wrap: anywhere }
form .limits { margin-bottom: 1.5rem }
form {
  display: flex;
  flex-direction: column;
  min-width: 0;
  background: var(--surface);
  padding: var(--gutter) var(--gutter) 0;
  border-radius: 0 var(--radius) var(--radius) 0;
}
button, label { cursor: pointer; font: inherit; touch-action: manipulation }
button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: .5rem;
  min-height: 2.75rem;
  padding: .55rem 1.15rem;
  font-size: .9375rem;
  font-weight: 600;
  border: 1px solid var(--edge);
  border-radius: .55rem;
  background: var(--surface);
  color: var(--ink);
}
button:enabled:hover, label:hover { background: var(--hover) }
button:enabled:active { transform: translateY(1px) }
button:focus-visible, label:has(:focus-visible), summary:focus-visible {
  outline: 3px solid var(--focus);
  outline-offset: 3px;
  z-index: 1;
}
.quick { display: grid; grid-template-columns: repeat(3,minmax(0,1fr)); gap: .65rem; margin: 1.5rem 0 .5rem }
.quick button { padding-inline: .25rem }
.local { display: flex; flex-wrap: wrap; gap: .5rem; padding-bottom: .35rem }
.local p { flex-basis: 100%; color: var(--warning); font-size: .875rem }
.local span { align-self: center; font-size: .875rem; color: var(--muted) }
.quick p { grid-column: 1 / -1; font-size: .875rem }
.quick p strong { font-weight: 650 }
.local button { padding: .35rem .85rem; font-size: .875rem }
.quick:not(:has(button:nth-child(3))) { grid-template-columns: repeat(2,minmax(0,1fr)) }
.quick button[aria-pressed=true], .local button[aria-pressed=true], fieldset label:has(:checked) {
  color: var(--accent);
  background: var(--selected);
  border-color: var(--accent);
}
.area {
  display: grid;
  grid-template-columns: minmax(0,1fr) 18.75rem;
  align-items: center;
  gap: 1.5rem;
  padding-block: 1.1rem;
}
.area + .area { border-top: 1px solid var(--line) }
.area p { font-size: .875rem; line-height: 1.4; margin-top: .2rem }
.choices {
  display: grid;
  grid-template-columns: 1fr 1fr 1.7fr;
  background: var(--well);
  border-radius: .65rem;
  padding: .2rem;
  gap: .15rem;
}
.choices:not(:has(label:nth-child(3))) { grid-template-columns: repeat(2, 1fr) }
.choices label {
  position: relative;
  display: grid;
  align-items: center;
  justify-items: center;
  min-height: 2.75rem;
  border-radius: .45rem;
  font-size: .875rem;
  font-weight: 550;
  color: var(--muted);
  text-align: center;
}
.choices input { position: absolute; inset: 0; width: 100%; height: 100%; margin: 0; opacity: 0; cursor: inherit }
.choices label:has(:checked) { background: var(--accent); color: var(--on-accent); font-weight: 650 }
.choices label:has([value=none]:checked) {
  background: var(--surface);
  color: var(--ink);
  box-shadow: 0 0 0 1.5px var(--muted), 0 1px 3px #0b234438;
}
.choices label:has(:disabled) { cursor: not-allowed; opacity: .68; background: none }
fieldset { border: 0; padding: 0; min-width: 0; margin-block: 1.75rem }
legend { padding: 0; font-size: .875rem; color: var(--muted); font-weight: 550 }
fieldset label { display: flex; align-items: center; gap: .7rem; margin-top: .55rem; padding: 1rem; border: 1px solid var(--edge); border-radius: .625rem; font-weight: 600 }
fieldset input { margin: 0; width: 1.2rem; height: 1.2rem; flex: none }
footer {
  position: sticky;
  z-index: 2;
  bottom: 0;
  display: flex;
  align-items: center;
  justify-content: flex-end;
  flex-wrap: wrap;
  gap: .75rem;
  margin: auto calc(-1 * var(--gutter)) 0;
  padding: 1.25rem var(--gutter);
  background: var(--surface);
  border-top: 1px solid var(--line);
  border-bottom-right-radius: var(--radius);
}
.impact { margin-right: auto; flex: 1 1 14rem; font-variant-numeric: tabular-nums }
.impact p { font-size: .875rem }
#review { color: var(--accent); font-weight: 550 }
#review summary { width: fit-content; padding-block: .15rem }
.review-body { font-weight: 400; color: var(--ink); margin-block: .5rem }
#review:not(.inline) .review-body { max-height: 50vh; overflow-y: auto }
footer:has(#review.inline[open]) { position: static }
.scope-alert { color: var(--warning) }
.area:not(:has([value=read]:checked)) .scope-alert { display: none }
.review-body aside { margin-block: .5rem; color: var(--warning); background: var(--well); padding: .6rem }
.review-body p { margin-block: .35rem }
.review-body h3 { margin-top: 1rem; font-size: .9375rem }
.review-body ul { margin: .5rem 0 0; padding-left: 1.25rem }
.review-body li { margin-block: .5rem }
footer:has(#review[open]) .impact { flex-basis: 100% }
[role=alert] { padding: .875rem 1rem; margin-bottom: 1rem; color: var(--warning); background: var(--well); border-radius: .5rem }
.section:has(input:checked:not([value=none])) .tally:empty::after { content: "Selected" }
#full { display: flex; gap: .4rem; color: var(--warning); font-weight: 550; margin-top: .25rem }
.actions { display: flex; gap: .65rem }
button[value=approve] { background: var(--accent); color: var(--on-accent); border-color: transparent }
button[value=approve]:enabled:hover { background: color-mix(in srgb, var(--accent) 86%, var(--ink)) }
button:disabled { background: var(--well); color: var(--muted); cursor: not-allowed }
@media (prefers-reduced-motion: no-preference) {
  .section > summary svg { transition: transform .16s ease-out }
  .choices label, button { transition: color .16s ease-out, background-color .16s ease-out, box-shadow .16s ease-out }
}
@media (max-width: 66rem) {
  :root { --gutter: 1.5rem }
  main { padding: 1rem }
  .request { grid-template-columns: 19rem minmax(0,1fr) }
  .identity { padding: var(--gutter) }
  .area { gap: 1rem; grid-template-columns: minmax(0,1fr) 17rem }
  .actions button { padding-inline: .875rem }
}
@media (max-width: 56rem) {
  main { max-width: 45rem }
  .request { display: block }
  .identity { position: static }
  dl { margin: 1.25rem 0 }
  dt { margin-top: .85rem }
  .identity .limits { margin-top: 1rem; padding-top: 1rem }
  form, footer { border-radius: 0 0 var(--radius) var(--radius) }
}
@media (max-width: 39rem) {
  :root { --gutter: 1.2rem; --radius: 0 }
  main:has(.request) { padding: 0 }
  h1, h2 { font-size: 1.35rem }
  h1 + p, h2 + p { margin-top: .35rem }
  dl { margin: 1rem 0 0 }
  dt { margin-top: .75rem }
  dd { margin-top: .1rem }
  aside { margin-top: 1rem; padding: .75rem }
  .identity .limits { margin-top: .85rem; padding-top: .85rem }
  .area { grid-template-columns: 1fr; gap: .75rem; padding-block: 1rem }
  .quick { gap: .4rem; margin: 1rem 0 0 }
  .quick button { font-size: .875rem; gap: .25rem }
  .section > summary { gap: .2rem .4rem }
  .tally { max-width: 9.75rem; text-align: right }
  .local span { flex-basis: 100% }
  .local button { flex: 1; padding-inline: .3rem }
  .quick svg { display: none }
  footer { padding-block: .875rem max(.875rem, env(safe-area-inset-bottom)); gap: .5rem }
  .impact { flex-basis: 100% }
  .actions { width: 100% }
  .actions button { padding-inline: .45rem; flex: 1 }
  .actions button[value=approve] { flex-grow: 2 }
}
footer.long, .identity:has(details[open]) { position: static }
@media (max-height: 45rem) {
  .identity { position: static }
}
@media (max-height: 40rem) {
  footer { position: static }
}
@supports not selector(label:has(:checked)) {
  .choices input { position: static; width: 1em; height: 1em; opacity: 1 }
}
@media (forced-colors: active) {
  .choices label:has(:checked), [data-set][aria-pressed=true] { border: 2px solid Highlight }
  .choices label:has(:disabled) { color: GrayText; opacity: 1 }
}
`;
