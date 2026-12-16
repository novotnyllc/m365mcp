// The native radios are the only source of submitted permissions, with or without this enhancement.
export const controls = `
const rows = Array.from(document.querySelectorAll(".area"), row => ({
  section: row.closest(".section"),
  label: row.querySelector("h3").textContent,
  effect: row.querySelector(".effect")?.textContent,
  warning: row.querySelector(".scope-alert")?.textContent,
  action: row.hasAttribute("data-action"),
  none: row.querySelector('input[value="none"]'),
  read: row.querySelector('input[value="read"]'),
  write: row.querySelector('input[value="write"]'),
  advanced: row.hasAttribute("data-advanced"),
}));
const review = document.querySelector("#review");
const areas = rows.filter(row => !row.advanced);
const advanced = rows.find(row => row.advanced);
const sections = Array.from(document.querySelectorAll(".section"), section => ({
  tally: section.querySelector(".tally"),
  preview: section.querySelector(".preview"),
  members: rows.filter(row => row.section === section),
}));
const shortcuts = Array.from(document.querySelectorAll("[data-set]"), button => {
  const section = button.closest(".section");
  return { button, members: section ? rows.filter(row => row.section === section) : rows };
});

function choice(row, level) {
  if (row.advanced) return row.none;
  if (level === "write" && row.write) return row.write;
  if (level !== "none" && row.read) return row.read;
  return row.none;
}

function update() {
  if (advanced) {
    const read = areas.every(row => row.action || !row.none.checked);
    const write = areas.every(row => choice(row, "write").checked);
    if (advanced.read) advanced.read.disabled = !read;
    if (advanced.write) advanced.write.disabled = !write;
    if ((advanced.write?.checked && !write) || (advanced.read?.checked && !read)) {
      advanced.none.checked = true;
    }
  }
  for (const { tally, preview, members } of sections) {
    const selected = members.filter(row => !row.none.checked);
    const writes = selected.filter(row => row.write?.checked);
    const count = selected.length;
    const reads = count - writes.length;
    const fraction = members.length === 1 ? "" : count + " of " + members.length + " · ";
    tally.textContent = count ? fraction + (writes.length ? (reads ? "Mixed" : "Write access") : "Read-only tools") : "All off";
    preview.textContent = (count ? selected : members).map(row =>
      row.label + (reads && writes.length ? (row.read?.checked ? " (read)" : " (write)") : "")
    ).join(" · ");
  }
  for (const { button, members } of shortcuts) {
    const selected = members.every(row => choice(row, button.dataset.set).checked);
    button.setAttribute("aria-pressed", String(selected));
  }
  const count = rows.filter(row => !row.none.checked).length;
  const writes = rows.filter(row => row.write?.checked);
  const actions = writes.filter(row => !row.advanced && (row.action || writes.length <= 3)).map(row => row.label);
  const selection = count + " of " + rows.length + (rows.length === 1 ? " area" : " areas");
  let summary = "No access selected";
  if (count) summary = selection + " · " + (writes.length ? writes.length + " with write access" : "Read-only tools");
  if (advanced?.write?.checked) summary = "Full access including “" + advanced.label + "”";
  if (advanced?.read?.checked) summary += " · " + advanced.label;
  if (actions.length) summary += " · " + actions.join(", ");
  document.querySelector("#summary").textContent = summary;
  document.querySelector("#full").hidden = !advanced?.write?.checked;
  document.querySelector('button[value="approve"]').disabled = count === 0;
  const warnings = rows.filter(row => row.read?.checked && row.warning);
  review.querySelector("summary").textContent = writes.length
    ? "Review connection and write access (" + writes.length + ")"
    : "Review connection and access";
  review.querySelector("ul").replaceChildren(...[...warnings, ...writes].map(row => {
    const entry = document.createElement("li");
    const label = document.createElement("strong");
    label.textContent = row.label;
    if (row.read?.checked) entry.className = "scope-alert";
    entry.append(label, " · ", row.read?.checked ? row.warning : row.effect);
    return entry;
  }));
}

for (const { button, members } of shortcuts) {
  button.addEventListener("click", () => {
    for (const row of members) choice(row, button.dataset.set).checked = true;
    update();
  });
}
document.querySelector("form").addEventListener("change", update);
window.addEventListener("pageshow", update);
update();
for (const group of document.querySelectorAll(".quick, .local")) group.hidden = false;

// Let long reviews use the page's scroll area instead of trapping the user in a sticky footer.
review.classList.add("inline");
review.addEventListener("toggle", () => {
  if (review.open) review.scrollIntoView({ block: "start" });
});

// Long custom permission names must never turn the sticky summary into an overlay.
const footer = document.querySelector("footer");
new ResizeObserver(() => {
  if (!review.open) footer.classList.toggle("long", footer.offsetHeight > 0.33 * window.innerHeight);
}).observe(footer);
`;
