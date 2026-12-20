// Filtering never changes or disables the checkboxes posted to the broker.
const js = `(() => {
  const root = document.querySelector(".scope-picker");
  if (!root) return;
  const rows = Array.from(root.querySelectorAll(".scope-row"));
  const groups = Array.from(root.querySelectorAll("details"));
  const search = root.querySelector('input[type="search"]');
  const normalize = value => value.normalize("NFKC").toLowerCase().trim();
  const index = rows.map(row => normalize([row.closest("details")?.querySelector("strong").textContent || "", row.textContent].join(" ")));
  const checked = el => el.querySelectorAll("input:checked").length;
  function update() {
    const names = Array.from(root.querySelectorAll("input:checked"), input => input.value);
    root.querySelector("b").textContent = names.length;
    const selected = root.querySelector("[data-selected]");
    selected.querySelector("span").textContent = names.join(", ");
    selected.hidden = !names.length;
    for (const group of groups) {
      const count = group.querySelector("[data-count]");
      const n = checked(group);
      count.textContent = n + " / " + group.querySelectorAll(".scope-row").length;
      count.hidden = false;
      count.toggleAttribute("data-active", n > 0);
    }
  }
  let prior;
  function filter() {
    const words = normalize(search.value).split(/\\s+/).filter(Boolean);
    if (words.length && !prior) prior = groups.map(group => group.open);
    rows.forEach((row, i) => row.hidden = !words.every(word => index[i].includes(word)));
    groups.forEach((group, i) => {
      group.hidden = !group.querySelector(".scope-row:not([hidden])");
      if (prior) group.open = words.length ? !group.hidden : prior[i];
    });
    if (!words.length) prior = undefined;
    root.querySelector("[data-empty]").hidden = rows.some(row => !row.hidden);
  }
  search.addEventListener("input", filter);
  search.addEventListener("keydown", event => {
    if (event.key === "Enter") event.preventDefault();
    if (event.key === "Escape") { search.value = ""; filter(); }
  });
  root.addEventListener("change", update);
  root.querySelector(".scope-filter").hidden = false;
  update();
})();`;

const css = `
.scope-picker { margin-top:18px; overflow-wrap:anywhere }
.scope-picker [hidden] { display:none }
.scope-picker p { margin:0 0 10px }
.scope-audience,.scope-info,.scope-filter,.scope-picker [data-count] { color:var(--muted); font-size:.875rem }
.scope-filter,.scope-name,.scope-picker summary,.scope-row { display:flex; align-items:center; gap:10px }
.scope-filter { flex-wrap:wrap; margin:18px 0 12px }
.scope-filter input { flex:1 1 13rem; width:100%; min-width:0; min-height:44px; border:1px solid var(--line);
  border-radius:9px; background:var(--surface); color:var(--ink); padding:8px 12px; font:inherit }
.scope-filter input::placeholder { color:var(--muted); opacity:1 }
.scope-picker details,.scope-picker>.scope-row { margin:8px 0; border:1px solid var(--line); border-radius:10px }
.scope-picker summary { color:var(--ink); padding:14px; min-height:52px; list-style:none }
.scope-picker summary::-webkit-details-marker { display:none }
.scope-picker summary strong { flex:1 }
.scope-picker summary svg { color:var(--accent); flex:none }
.scope-picker summary .pick-arrow { color:var(--muted) }
.scope-picker details[open] .pick-arrow { transform:rotate(90deg) }
.scope-picker [data-active],.scope-filter b { color:var(--accent) }
.scope-row { align-items:flex-start; padding:13px 14px; border-top:1px solid var(--line); cursor:pointer }
.scope-row:hover,.scope-picker summary:hover { background:var(--subtle) }
.scope-row:has(input:checked) { background:color-mix(in srgb,var(--accent) 8%,var(--surface)) }
.scope-row>span { min-width:0; flex:1 }
.scope-name { flex-wrap:wrap; gap:4px 10px }
.scope-name code { font-size:.875rem; font-weight:600; color:var(--ink); overflow-wrap:anywhere }
.scope-info { display:block; margin-top:3px }
.scope-mode { color:var(--muted); font-size:.8125rem; font-weight:600 }
.scope-row[data-mode=shared] .scope-mode { color:var(--accent) }
.scope-row:is([data-mode=write],[data-mode=send]) .scope-mode { color:var(--warn); border:1px solid currentColor; border-radius:5px; padding:0 6px }
@media(max-width:440px) {
  .scope-picker summary,.scope-row { padding:12px 10px; gap:8px }
  .scope-picker summary svg.workload-icon { width:20px }
  .scope-name code { font-size:.8125rem }
}
@media(forced-colors:active) {
  .scope-row:has(input:checked) { outline:2px solid Highlight; outline-offset:-2px }
  .scope-picker svg { color:CanvasText }
}
`;
export const choiceAssets = { css, js };
