// The native radios are the only source of submitted permissions, with or without this enhancement.
export const controls = `
const rows = Array.from(document.querySelectorAll(".area"), row => ({
  label: row.querySelector("h3").textContent,
  none: row.querySelector('input[value="none"]'),
  read: row.querySelector('input[value="read"]'),
  write: row.querySelector('input[value="write"]'),
  advanced: row.hasAttribute("data-advanced"),
}));
const areas = rows.filter(row => !row.advanced);
const advanced = rows.find(row => row.advanced);
const quick = document.querySelector(".quick");
const buttons = quick.querySelectorAll("button");

function choice(row, level) {
  if (level === "write" && row.write) return row.write;
  if (level !== "none" && row.read) return row.read;
  return row.none;
}

function update() {
  if (advanced) {
    const read = areas.every(row => !row.read || !row.none.checked);
    const write = areas.every(row => choice(row, "write").checked);
    if (advanced.read) advanced.read.disabled = !read;
    if (advanced.write) advanced.write.disabled = !write;
    if ((advanced.write?.checked && !write) || (advanced.read?.checked && !read)) {
      choice(advanced, read ? "read" : "none").checked = true;
    }
  }
  for (const button of buttons) {
    const selected = rows.every(row => choice(row, button.dataset.set).checked);
    button.setAttribute("aria-pressed", String(selected));
  }
  const count = rows.filter(row => !row.none.checked).length;
  const writes = rows.filter(row => row.write?.checked);
  const actions = writes.filter(row => !row.read && !row.advanced).map(row => row.label);
  const selection = count + " of " + rows.length + (rows.length === 1 ? " area" : " areas");
  let summary = "No access selected";
  if (count) summary = selection + " · " + (writes.length ? writes.length + " with write access" : "Read only");
  if (advanced?.write?.checked) summary = "Full access";
  if (advanced?.read?.checked) summary += " · " + advanced.label;
  if (actions.length) summary += " · Includes “" + actions.join("”, “") + "”";
  document.querySelector("#summary").textContent = summary;
  document.querySelector("#full").hidden = !advanced?.write?.checked;
  document.querySelector('button[value="approve"]').disabled = count === 0;
}

for (const button of buttons) {
  button.addEventListener("click", () => {
    for (const row of rows) choice(row, button.dataset.set).checked = true;
    update();
  });
}
document.querySelector("form").addEventListener("change", update);
window.addEventListener("pageshow", update);
update();
quick.hidden = false;

// Long custom permission names must never turn the sticky summary into an overlay.
const footer = document.querySelector("footer");
new ResizeObserver(() => {
  footer.classList.toggle("long", footer.offsetHeight > 0.33 * window.innerHeight);
}).observe(footer);
`;
