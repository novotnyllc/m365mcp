// The script uses only native inputs already emitted by the broker. Posted values remain
// ordinary name=right checkboxes, including when scripts are unavailable.
const js = `(() => {
  const picker = document.querySelector(".access-picker");
  if (!picker) return;
  const inputs = block => Array.from(block.querySelectorAll('input[name="right"]'));
  const blocks = picker.querySelectorAll("[data-block]");
  const text = picker.dataset;
  function matches(input, preset) {
    return preset !== "off" && (input.dataset.access === "read" ||
      (preset === "write" && input.dataset.access === "write"));
  }
  function refresh() {
    for (const block of blocks) {
      const boxes = inputs(block);
      const state = ["off","read","write"].find(level => boxes.every(box => box.checked === matches(box,level)));
      const output = block.querySelector("[data-state]");
      output.textContent = state ? output.dataset[state] : text.mixed;
      output.dataset.active = state === "off" ? "no" : "yes";
      for (const button of block.querySelectorAll("[data-preset]")) {
        if (button.closest("[data-block]") === block) {
          button.setAttribute("aria-pressed", String(button.dataset.preset === state));
        }
      }
    }
    let added = 0, removed = 0, selected = 0;
    for (const box of inputs(picker)) {
      if (box.checked) selected++;
      const diff = box.checked !== box.defaultChecked;
      if (diff && box.checked) added++;
      if (diff && !box.checked) removed++;
      const change = box.closest("label").querySelector("[data-change]");
      change.textContent = diff ? box.checked ? text.added : text.removed : "";
      change.dataset.removed = String(!box.checked);
    }
    const counts = [text.selected + " " + selected];
    if (text.replacing && (added || removed)) {
      counts.push(text.added + " " + added, text.removed + " " + removed);
    }
    picker.querySelector("[data-tally]").textContent = counts.join(" · ");
  }
  picker.addEventListener("click", event => {
    const button = event.target.closest("[data-preset]");
    if (!button) return;
    for (const box of inputs(button.closest("[data-block]"))) {
      box.checked = matches(box, button.dataset.preset);
    }
    refresh();
  });
  picker.addEventListener("change", refresh);
  window.addEventListener("pageshow", refresh);
  refresh();
  picker.querySelectorAll("[data-enhance]").forEach(el => el.hidden = false);
})();`;

const css = `
.access-picker {
  font-size: .9375rem;
  line-height: 1.45;
  overflow-wrap: anywhere;
  --pick-space: clamp(12px, 3vw, 20px);
}
.access-picker [hidden] { display: none !important }
.access-picker .pick-intro { color: var(--muted); margin: 0 0 16px }
.access-picker .pick-head, .access-picker .pick-sub, .access-picker .pick-title {
  display: flex; align-items: center; gap: 10px; min-width: 0; flex-wrap: wrap;
}
.access-picker .pick-head, .access-picker .pick-sub { justify-content: space-between }
.access-picker .pick-group {
  margin: 0; border: 1px solid var(--line); border-radius: 12px;
  background: var(--surface); padding: 0;
}
.access-picker .pick-group + .pick-group { margin-top: 10px }
.access-picker .pick-head {
  list-style: none; padding: 14px var(--pick-space); background: var(--subtle);
  border-radius: 11px; color: var(--ink);
}
.access-picker .pick-head::-webkit-details-marker { display: none }
.access-picker summary.pick-head { cursor: pointer }
.access-picker summary.pick-head::after { content: none }
.access-picker .pick-group[open] > .pick-head, .access-picker section.pick-group > .pick-head {
  border-radius: 11px 11px 0 0; border-bottom: 1px solid var(--line);
}
.access-picker .pick-name { font-size: 1.125rem; font-weight: 650; line-height: 1.25; margin: 0 }
.access-picker svg { display: block; flex: none; color: var(--accent) }
.access-picker [open] > summary .pick-arrow { transform: rotate(90deg) }
.access-picker [data-state], .access-picker [data-change], .access-picker [data-tally] {
  font-size: .8125rem; font-weight: 600; color: var(--muted)
}
.access-picker [data-state][data-active="yes"], .access-picker [data-change] { color: var(--accent) }
.access-picker [data-change][data-removed=true] { color: var(--danger) }
.access-picker .pick-sub { padding: 14px var(--pick-space) 4px }
.access-picker .pick-sub h3 { margin: 0; font-size: .9375rem; font-weight: 650; color: var(--ink) }
.access-picker .pick-section + .pick-section { border-top: 1px solid var(--line) }
.access-picker .pick-options {
  display: inline-flex; gap: 2px; flex-wrap: wrap; max-width: 100%;
  border-radius: 9px; padding: 3px; background: var(--surface); border: 1px solid var(--line);
}
.access-picker .pick-options button {
  box-sizing: border-box; flex: 1 0 auto; max-width: 100%; margin: 0; min-height: 34px;
  border: 1px solid transparent; border-radius: 6px; padding: 5px 12px;
  font: inherit; line-height: 1.25; font-size: .875rem; font-weight: 550;
  background: transparent; color: var(--ink); cursor: pointer;
}
.access-picker .pick-options button:hover { background: var(--subtle) }
.access-picker button[aria-pressed=true], .access-picker button[aria-pressed=true]:hover {
  background: var(--accent); color: var(--accent-ink); font-weight: 650;
}
.access-picker .pick-row {
  display: grid; align-items: start; grid-template-columns: 20px minmax(0,1fr) auto;
  gap: 2px 12px; padding: 12px var(--pick-space); margin: 0;
  cursor: pointer; color: var(--ink); border-radius: 8px;
}
.access-picker .pick-row input { width: 20px; height: 20px; margin: 1px 0 0; accent-color: var(--accent) }
.access-picker .pick-row:hover, .access-picker .pick-row:focus-within { background: var(--subtle) }
.access-picker .pick-row strong { font-weight: 600; font-size: .9375rem }
.access-picker .pick-description, .access-picker .pick-info {
  display: block; color: var(--muted); font-size: .875rem;
}
.access-picker .pick-row code {
  background: none; font-size: .8125rem; padding: 2px 0 0; color: var(--muted); overflow-wrap: anywhere;
}
.access-picker .pick-alert { color: var(--warn); font-weight: 600; margin: 0; padding: 14px var(--pick-space) 0 }
.access-picker .pick-note { margin: 4px var(--pick-space); font-size: .875rem; color: var(--muted) }
.access-picker .pick-info { margin: 14px 0 0 }
.access-picker .pick-info p { margin: 6px 0 0 }
.access-picker .pick-pending { padding: 14px var(--pick-space); font-size: .875rem }
.access-picker .pick-pending li { margin-block: 4px }
.access-picker .pick-pending ul { margin: 6px 0 0; padding-inline-start: 1.2em }
.access-picker [data-tally] { margin: 16px 0 0; font-variant-numeric: tabular-nums }
.access-picker :is(summary,input,button):focus-visible { outline: 3px solid var(--focus); outline-offset: 2px }
@media (max-width: 650px) {
  .access-picker .pick-row { grid-template-columns: 20px minmax(0,1fr) }
  .access-picker .pick-row code { grid-column: 2 }
  .access-picker .pick-options { display: flex; width: 100% }
  .access-picker .pick-options button { min-height: 40px; padding-inline: 6px }
}
@media (forced-colors: active) {
  .access-picker button[aria-pressed=true] { border-color: Highlight; text-decoration: underline }
  .access-picker svg { color: CanvasText }
}
`;

export const choiceAssets = { css, js };
