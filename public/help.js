const form = document.querySelector("form");
const input = document.getElementById("query");
const area = document.getElementById("area");
const topics = Array.from(document.querySelectorAll("details"), node => ({
  node,
  text: [node.id, node.dataset.area, node.dataset.services, ...Array.from(node.querySelectorAll("summary,p,dt,dd"), el => el.textContent)].join(" ").toLowerCase().replaceAll("_", " "),
}));

function search() {
  const words = input.value.toLowerCase().split(/[\s_]+/).filter(Boolean);
  let guides = 0;
  let tools = 0;
  for (const {node, text} of topics) {
    const shared = node.id === "list_accounts" && area.value !== "guide";
    node.hidden = Boolean((area.value && node.dataset.area !== area.value && !shared) || !words.every(word => text.includes(word)));
    if (!node.hidden) {
      if (node.dataset.area === "guide") guides++;
      else tools++;
    }
  }
  document.getElementById("guide").hidden = !guides;
  document.querySelector("section").hidden = !tools;
  const count = guides + tools;
  document.querySelector('[role="status"]').textContent = count ? count + (count === 1 ? " result" : " results") : "No results. Clear the filters or try a provider or tool name.";
}

function reveal() {
  const target = document.getElementById(location.hash.slice(1));
  if (target?.tagName !== "DETAILS") return;
  form.reset();
  target.open = true;
  target.scrollIntoView();
}

form.hidden = false;
form.addEventListener("submit", event => event.preventDefault());
form.addEventListener("input", search);
form.addEventListener("reset", () => {
  input.value = "";
  area.value = "";
  for (const {node} of topics) node.open = false;
  search();
  input.focus();
});
window.addEventListener("hashchange", reveal);
search();
reveal();
