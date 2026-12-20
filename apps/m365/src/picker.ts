// The script uses only native inputs already emitted by the broker. Posted values remain
// ordinary name=right checkboxes, including when scripts are unavailable.
const js = `(() => {
  const picker = document.querySelector(".access-picker");
  if (!picker) return;
  const inputs = block => Array.from(block.querySelectorAll('input[name="right"]'));
  const choices = new Map(inputs(picker).map(box => [box.value, box]));
  const needs = new Map(Array.from(choices.values(), box => [box, JSON.parse(box.dataset.needs || box.closest("[data-series-needs]")?.dataset.seriesNeeds || "[]")]));
  function dependencies() {
    const ready = new Set();
    const allowed = groups => groups.every(group => group.some(id => ready.has(id)));
    // Only selected roots can satisfy a prerequisite. A cycle alone cannot.
    let previous;
    do {
      previous = ready.size;
      for (const [box, groups] of needs) if (box.checked && allowed(groups)) ready.add(box.value);
    } while (ready.size !== previous);
    const updated = new Set();
    for (const [box, groups] of needs) {
      if (!groups.length) continue;
      const missing = !allowed(groups);
      box.disabled = missing && !box.checked;
      box.setAttribute("aria-invalid", String(missing && box.checked));
      const label = box.closest("label");
      label.toggleAttribute("data-missing", missing);
      const hints = label.closest(".pick-series")?.querySelector("p") || label;
      if (updated.has(hints)) continue;
      updated.add(hints);
      for (const hint of hints.querySelectorAll("[data-group]")) {
        hint.hidden = groups[Number(hint.dataset.group)].some(id => ready.has(id));
      }
      const options = label.nextElementSibling;
      if (options?.matches(".pick-needs")) options.hidden = !missing;
    }
  }
  const blocks = picker.querySelectorAll("[data-block]");
  const text = picker.dataset;
  function matches(input, preset) {
    return preset !== "off" && (input.dataset.access === "read" ||
      (preset === "write" && input.dataset.access === "write"));
  }
  function expand(button, open) {
    document.getElementById(button.getAttribute("aria-controls")).hidden = !open;
    button.setAttribute("aria-expanded", String(open));
  }
  const search = picker.querySelector("[data-search]");
  const normalize = value => value.normalize("NFKC").toLowerCase().trim();
  const index = new Map();
  if (search) for (const box of choices.values()) {
    const row = box.closest("label");
    index.set(row, normalize([row.closest("[data-workload]").getAttribute("aria-label"),
      row.dataset.topic, row.querySelector("strong").textContent, box.value,
      row.querySelector("code")?.textContent || row.closest(".pick-series")?.querySelector("code")?.textContent].join(" ")));
  }
  // Pending permissions expose only their listed names. Never index descriptions,
  // prerequisite text, or undisclosed scopes and identifiers for these entries.
  if (search) for (const item of picker.querySelectorAll(".pick-pending li")) {
    index.set(item, normalize(item.textContent));
  }
  let previous;
  function filter() {
    const terms = normalize(search.value).split(/\\s+/).filter(Boolean);
    const active = !!terms.length;
    if (active && !previous) {
      previous = new Map();
      for (const node of picker.querySelectorAll("[data-expand], .pick-topic, .pick-series")) {
        previous.set(node, node.matches("details") ? node.open : node.getAttribute("aria-expanded") === "true");
      }
    }
    let visible = 0;
    for (const [row, key] of index) {
      row.hidden = !terms.every(term => key.includes(term));
      if (!row.hidden) visible++;
    }
    for (const node of picker.querySelectorAll("[data-workload], .pick-section, .pick-topic, .pick-series")) {
      node.hidden = active && !node.querySelector(".pick-row:not([hidden]), .pick-pending li:not([hidden])");
    }
    picker.toggleAttribute("data-filtered", active);
    picker.querySelector("[data-clear]").hidden = !search.value;
    picker.querySelector("[data-empty]").hidden = !active || visible > 0;
    if (!previous) return;
    updateTally();
    for (const [node, open] of previous) {
      if (node.matches("details")) node.open = active || open;
      else expand(node, active || open);
    }
    if (!active) previous = null;
  }
  function clearSearch() {
    if (!search) return;
    search.value = "";
    filter();
  }
  function reveal(box) {
    clearSearch();
    expand(box.closest("[data-workload]").querySelector("[data-expand]"), true);
    for (let node = box.parentElement; node && node !== picker; node = node.parentElement) {
      if (node.matches("details")) node.open = true;
    }
    box.focus({preventScroll:true});
    box.scrollIntoView({block:"center"});
  }
  search?.addEventListener("input", filter);
  search?.addEventListener("keydown", event => {
    if (event.key === "Enter" || event.key === "Escape") event.preventDefault();
    if (event.key === "Escape") clearSearch();
  });
  picker.querySelector("[data-clear]")?.addEventListener("click", () => {
    clearSearch();
    search.focus();
  });
  function summarize(block, boxes, checked, incomplete) {
    const summary = block.querySelector("[data-summary]");
    const separate = checked.filter(box => box.dataset.access === "individual");
    const parts = [];
    const compact = separate.length > 3;
    if (compact) {
      for (const [kind, name] of [["read", text.read], ["change", text.changes], ["program", "JavaScript"]]) {
        const count = checked.filter(box => box.closest("label").dataset.kind === kind).length;
        if (count) parts.push(name + "\\u00a0" + count);
      }
    }
    for (const box of separate) {
      const row = box.closest("label");
      const status = row.querySelector("[data-requires]")?.textContent;
      if (!compact || status) parts.push([row.querySelector("strong").textContent, status].filter(Boolean).join(" · "));
    }
    if (text.replacing) {
      const added = checked.filter(box => !box.hasAttribute("data-prior")).length;
      const removed = boxes.filter(box => !box.checked && box.hasAttribute("data-prior")).length;
      if (added) parts.push(text.added + " " + added);
      if (removed) parts.push(text.removed + " " + removed);
    }
    if (incomplete) parts.push(text.missing);
    summary.textContent = parts.join(" · ");
    summary.hidden = !parts.length;
  }
  function refresh(announcement) {
    dependencies();
    for (const status of picker.querySelectorAll("[data-requires]")) {
      const box = status.closest("label").querySelector("input");
      const required = choices.get(status.dataset.requires);
      const restored = box.hasAttribute("data-prior") && !required?.hasAttribute("data-prior");
      const message = !required?.checked ? status.dataset.off : restored ? status.dataset.resumes : "";
      status.textContent = box.checked ? message : "";
      status.hidden = !status.textContent;
    }
    for (const badge of picker.querySelectorAll("[data-picked]")) {
      const boxes = inputs(badge.closest("details"));
      const count = boxes.filter(box => box.checked).length;
      const missing = boxes.some(box => box.getAttribute("aria-invalid") === "true");
      badge.textContent = missing ? " · " + text.missing : count ? " · " + text.selected + " " + count : "";
      badge.toggleAttribute("data-missing", missing);
    }
    for (const block of blocks) {
      const boxes = inputs(block);
      const incomplete = boxes.some(box => box.getAttribute("aria-invalid") === "true");
      const state = !incomplete && ["off","read","write"].find(level => boxes.every(box => box.checked === matches(box,level)));
      if (block.hasAttribute("data-subgroup")) {
        block.querySelector("[data-level]").value = state || "mixed";
        continue;
      }
      const clearGroup = block.querySelector("[data-clear-group]");
      if (clearGroup) {
        const empty = !boxes.some(box => box.checked);
        clearGroup.setAttribute("aria-disabled", String(empty));
        clearGroup.tabIndex = empty ? -1 : 0;
      }
      const checked = boxes.filter(box => box.checked);
      summarize(block, boxes, checked, incomplete);
      const output = block.querySelector("[data-state]");
      const single = boxes.length === 1 && boxes[0].dataset.access === "individual";
      output.textContent = state ? output.dataset[state] : single ? text.selected :
        text.mixed + " · " + text.selected + " " + checked.length;
      output.dataset.active = state === "off" ? "no" : "yes";
      output.hidden = !!state && !!block.querySelector("[data-preset]");
      for (const button of block.querySelectorAll("[data-preset]")) {
        if (button.closest("[data-block]") === block) {
          button.setAttribute("aria-pressed", String(button.dataset.preset === state));
        }
      }
    }
    for (const box of choices.values()) {
      const diff = box.checked !== box.hasAttribute("data-prior");
      const change = box.closest("label").querySelector("[data-change]");
      change.textContent = box.getAttribute("aria-invalid") === "true" ? text.missing :
        diff && text.replacing ? box.checked ? text.added : text.removed : "";
      change.dataset.removed = String(!box.checked);
    }
    updateTally(announcement);
  }
  function updateTally(announcement) {
    const total = picker.querySelectorAll('input[name="right"]:checked').length;
    const counts = [text.selected + " " + total];
    if (picker.hasAttribute("data-filtered")) {
      // A collapsed service still matches the search. Only the filter hides a row.
      const outside = picker.querySelectorAll('.pick-row[hidden] input[name="right"]:checked').length;
      counts[0] = search.dataset.filteredCount.replace("{total}", total).replace("{outside}", outside);
    }
    if (text.replacing) {
      const added = picker.querySelectorAll('input[name="right"]:checked:not([data-prior])').length;
      const removed = picker.querySelectorAll('input[data-prior]:not(:checked)').length;
      if (added || removed) counts.push(text.added + " " + added, text.removed + " " + removed);
    }
    if (announcement) counts.unshift(announcement);
    const tally = picker.querySelector("[data-tally]");
    const message = counts.join(" · ");
    if (tally.textContent !== message) tally.textContent = message;
  }
  function apply(control, preset) {
    if (picker.hasAttribute("data-filtered")) return;
    for (const box of inputs(control.closest("[data-block]"))) {
      box.checked = matches(box, preset);
    }
    refresh(control.dataset.cleared);
  }
  picker.closest("form")?.addEventListener("submit", event => {
    if (event.submitter?.value !== "allow") return;
    const invalid = picker.querySelector('[aria-invalid="true"]');
    if (!invalid) return;
    event.preventDefault();
    reveal(invalid);
  });
  picker.addEventListener("click", event => {
    if (event.target.closest("[data-go]")) {
      const targets = ["files.drives.list", "files.drive.root.children.list", "files.drive.item.children.list"]
        .map(id => choices.get(id)).filter(Boolean);
      const box = targets.find(item => !item.checked && !item.disabled) || targets[0];
      if (box) reveal(box);
      return;
    }
    const toggle = event.target.closest("[data-expand]");
    if (toggle) return expand(toggle, toggle.getAttribute("aria-expanded") !== "true");
    const clear = event.target.closest("[data-clear-group]");
    if (clear && clear.getAttribute("aria-disabled") === "false") return apply(clear, "off");
    const button = event.target.closest("[data-preset]");
    if (button) apply(button, button.dataset.preset);
  });
  picker.addEventListener("change", event => {
    if (event.target.matches("[data-level]")) apply(event.target, event.target.value);
    else refresh();
  });
  window.addEventListener("pageshow", () => { refresh(); if (search) filter(); });
  picker.querySelectorAll("[data-enhance]").forEach(el => el.hidden = false);
  refresh();
  picker.querySelectorAll("[data-expand]").forEach(button => {
    button.disabled = false;
    expand(button, button.closest("[data-workload]").hasAttribute("data-open"));
  });
})();`;

const css = `
.access-picker {
  font-size: .9375rem;
  line-height: 1.45;
  overflow-wrap: anywhere;
  --pick-space: clamp(12px, 3vw, 20px);
}
.access-picker [hidden], .access-picker[data-filtered] :is(.pick-options,[data-level],[data-reset],[data-summary]) { display: none !important }
.access-picker .pick-find { display:flex; gap:8px; align-items:center; margin: 12px 0 }
.access-picker .pick-find :is(input,button) { border:1px solid var(--muted); border-radius:8px; padding:8px 12px; background:var(--surface); color:var(--ink); min-height:44px }
.access-picker .pick-find input { flex:1; min-width:0; font-size:1rem }
.access-picker .pick-find input::placeholder { color:var(--muted); opacity:1 }
.access-picker [data-go] { margin:8px var(--pick-space) 0; padding: 8px; border:0; border-radius:6px; background:var(--subtle); color:var(--accent); cursor:pointer }
.access-picker .pick-find button { color:var(--accent); font-weight:600; cursor:pointer }
.access-picker [data-empty] { margin-block: 8px }
.access-picker .pick-intro { color: var(--muted); margin: 0 0 16px }
.access-picker .pick-head, .access-picker .pick-sub, .access-picker .pick-caption {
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
.access-picker .pick-head h2 { flex: 1 1 150px; min-width: 0; margin: 0 }
.access-picker [data-expand] {
  display: grid; grid-template-columns: 24px minmax(0,1fr) auto; align-items: center; gap: 10px;
  padding: 4px 0; border: 0; border-radius: 5px; background: none; text-align: start; color: var(--ink);
  width: 100%; font: inherit; font-weight: 650; font-size: 1.125rem; min-height: 40px; cursor: pointer;
}
.access-picker [data-expand]:hover .pick-name { text-decoration: underline }
.access-picker [data-expand]:disabled { cursor: default; opacity: 1 }
.access-picker .pick-wait { color: var(--warn); font-size: .8125rem }
.access-picker .pick-head:has([aria-expanded=true]) {
  border-radius: 11px 11px 0 0; border-bottom: 1px solid var(--line);
}
.access-picker svg { display: block; flex: none; color: var(--accent) }
.access-picker .workload-icon { width: 24px; height: 24px }
.access-picker .pick-caption { row-gap: 4px }
.access-picker .pick-arrow { width: 16px; height: 16px; margin-inline-end: 2px; transform-origin: center }
.access-picker [aria-expanded=true] .pick-arrow { transform: rotate(90deg) }
.access-picker [data-expand]:disabled .pick-arrow { display:none }
.access-picker [data-level] {
  border: 1px solid var(--line); border-radius: 7px; background: var(--surface); color: var(--ink);
  padding: 5px 8px; font-size: .875rem; max-width: 100%; min-height: 36px; cursor: pointer;
}
.access-picker [data-state], .access-picker [data-change], .access-picker [data-tally] {
  font-size: .8125rem; font-weight: 600; color: var(--muted)
}
.access-picker [data-state][data-active="yes"], .access-picker [data-change] { color: var(--accent) }
.access-picker [data-change][data-removed=true] { color: var(--danger) }
.access-picker .pick-sub { padding: 14px var(--pick-space) 4px }
.access-picker .pick-sub h3 { flex: 1 1 80px; margin: 0; font-size: .9375rem; font-weight: 650; color: var(--ink) }
.access-picker .pick-section + .pick-section { border-top: 1px solid var(--line) }
.access-picker .pick-options {
  display: inline-flex; gap: 2px; flex-wrap: wrap; max-width: 100%; min-width: min(100%, 236px);
  border-radius: 9px; padding: 3px; background: var(--surface); border: 1px solid var(--line);
}
.access-picker .pick-options button {
  box-sizing: border-box; flex: 1 0 auto; max-width: 100%; margin: 0; min-height: 34px;
  border: 1px solid transparent; border-radius: 6px; padding: 5px 12px;
  font: inherit; line-height: 1.25; font-size: .875rem; font-weight: 550;
  background: transparent; color: var(--ink); cursor: pointer;
}
.access-picker .pick-options button:hover { background: var(--subtle) }
.access-picker [data-clear-group] { white-space: normal; overflow-wrap: anywhere }
.access-picker .pick-options [aria-disabled=true] { color: var(--muted); cursor: default; background: var(--surface) }
.access-picker button[aria-pressed=true], .access-picker button[aria-pressed=true]:hover {
  background: var(--accent); color: var(--accent-ink); font-weight: 650;
}
.access-picker [data-preset=off][aria-pressed=true] {
  background: var(--subtle); color: var(--ink); border-color: var(--muted);
}
.access-picker .pick-row {
  display: grid; align-items: start; grid-template-columns: 20px minmax(0,1fr) auto;
  gap: 2px 12px; padding: 12px var(--pick-space); margin: 0;
  cursor: pointer; color: var(--ink); border-radius: 8px;
}
.access-picker .pick-row input { width: 20px; height: 20px; margin: 1px 0 0; accent-color: var(--accent) }
.access-picker .pick-row:hover, .access-picker .pick-row:focus-within { background: var(--subtle) }
.access-picker .pick-row:has(input:checked) strong { color: var(--accent) }
.access-picker .pick-row strong { font-weight: 600; font-size: .9375rem }
.access-picker .pick-description, .access-picker .pick-info {
  display: block; color: var(--muted); font-size: .875rem;
}
.access-picker .pick-row code {
  background: none; font-size: .8125rem; padding: 2px 0 0; color: var(--muted); overflow-wrap: anywhere;
}
.access-picker .pick-required { display: block; color: var(--muted); font-size: .8125rem }
.access-picker .pick-row[data-missing] .pick-required { color: var(--warn) }
.access-picker .pick-row:has(input[aria-invalid=false]:enabled) .pick-required { display: none }
.access-picker .pick-row:has(input:disabled) { cursor: default }
.access-picker [data-requires] { color: var(--warn); font-size: .875rem; font-weight: 600 }
.access-picker .pick-alert { color: var(--warn); font-weight: 600; margin: 0; padding: 14px var(--pick-space) 0 }
.access-picker [data-summary] { flex-basis: 100%; color: var(--warn); font-size: .8125rem; font-weight: 550 }
.access-picker [aria-expanded=true] [data-summary],
.access-picker .pick-group:has(.pick-pending[hidden]) .pick-wait,
.access-picker[data-filtered] .pick-group:not(:has(.pick-row:not([hidden]))) :is([data-go],[data-state]) { display: none }
.access-picker .pick-note { margin: 4px var(--pick-space); font-size: .875rem; color: var(--muted) }
.access-picker .pick-needs { margin: 0 var(--pick-space) 8px }
.access-picker .pick-row[hidden] + .pick-needs { display: none }
.access-picker [data-picked][data-missing] { color: var(--warn) }
.access-picker :is(.pick-topic,.pick-series) { margin: 12px var(--pick-space) var(--pick-space) }
.access-picker .pick-series > div { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 16rem), 1fr)) }
.access-picker .pick-series .pick-row { grid-template-columns: 20px minmax(0,1fr) }
.access-picker :is(.pick-topic,.pick-series) summary:focus-visible { outline: 3px solid var(--focus); outline-offset: 2px }
.access-picker .pick-info { margin: 14px 0 0 }
.access-picker .pick-info strong { display: block; color: var(--ink); margin-bottom: 4px }
.access-picker .pick-pending { padding: 14px var(--pick-space); font-size: .875rem }
.access-picker .pick-pending li { margin-block: 4px }
.access-picker .pick-pending ul { margin: 6px 0 0; padding-inline-start: 1.2em }
.access-picker [data-tally] { margin: 8px 0; font-variant-numeric: tabular-nums }
.access-picker :is(select,input,button) { scroll-margin-block: 10px }
.access-picker :is(select,input,button):focus-visible { outline: 3px solid var(--focus); outline-offset: 2px }
.access-picker .pick-options button:focus-visible { position: relative; outline-offset: 1px }
@media (max-width: 650px) {
  .access-picker .pick-head { gap: 4px; padding-block: 8px 12px }
  .access-picker [data-level] { min-height: 40px }
  .access-picker .pick-row { grid-template-columns: 20px minmax(0,1fr) }
  .access-picker .pick-row code { grid-column: 2 }
  .access-picker .pick-options { display: flex; width: 100% }
  .access-picker .pick-options button { min-height: 40px; padding-inline: 6px }
}
@media (forced-colors: active) {
  .access-picker button[aria-pressed=true] { border-color: Highlight; text-decoration: underline }
  .access-picker svg { color: ButtonText }
  .access-picker :is(select,input,button):focus-visible { outline-color: Highlight }
}
`;

export const choiceAssets = { css, js };
