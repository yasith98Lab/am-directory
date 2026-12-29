"use strict";

/* ---------- Settings ---------- */

// File names to look for, in order. The first one found is used.
const EXCEL_FILES = ["AM Company List.xlsx", "AM_Company_List.xlsx"];

// Sheet name in the workbook -> badge shown on the card.
const SHEETS = { AMUK_List: "AMUK", New_List: "NEW" };

const PER_PAGE = 12;

// Process column heading -> full name and explanation.
const PROCESSES = {
  BJT: ["Binder jetting", "A liquid binder is printed onto a bed of powder to bond it, layer by layer."],
  DED: ["Directed energy deposition", "Wire or powder is melted by a laser, arc or electron beam as it is deposited."],
  MEX: ["Material extrusion", "Filament or pellets are pushed through a heated nozzle. Often called FDM or FFF."],
  MJT: ["Material jetting", "Droplets of material are jetted onto the part and set, often with UV light."],
  PBF: ["Powder bed fusion", "A laser, electron beam or heat source fuses areas of a powder bed."],
  SHL: ["Sheet lamination", "Sheets of material are bonded together and cut to shape."],
  VPP: ["Vat photopolymerisation", "Liquid resin in a vat is cured by light. Includes SLA and DLP."],
};

const TRADES = { sells: "Sells", makes: "Makes", both: "Both", neither: "Neither" };

/* ---------- Reading the Excel file ---------- */

const clean = (value) => String(value ?? "").replace(/\s+/g, " ").trim();
const key = (value) => clean(value).toLowerCase();

async function fetchWorkbook() {
  for (const name of EXCEL_FILES) {
    // "no-cache" makes the browser check for a newer file on every visit.
    const response = await fetch(encodeURIComponent(name), { cache: "no-cache" });
    if (response.ok) return XLSX.read(await response.arrayBuffer());
    if (response.status !== 404) throw new Error(`The server returned error ${response.status} for "${name}".`);
  }
  throw new Error(`"${EXCEL_FILES[0]}" was not found. It must be in the same folder as index.html.`);
}

// Returns a safe http(s) address, or "" when there is no usable website.
function websiteUrl(text) {
  if (!text || /\s/.test(text) || !text.includes(".")) return "";
  try {
    const url = new URL(/^[a-z][a-z\d+.-]*:/i.test(text) ? text : `https://${text}`);
    return /^https?:$/.test(url.protocol) ? url.href : "";
  } catch {
    return "";
  }
}

function readSheet(workbook, sheetName, badge) {
  const actualName = workbook.SheetNames.find((name) => key(name) === key(sheetName));
  if (!actualName) throw new Error(`The sheet "${sheetName}" is missing from the Excel file.`);

  const [headings = [], ...rows] = XLSX.utils.sheet_to_json(workbook.Sheets[actualName], {
    header: 1, defval: "", blankrows: false, raw: false,
  });

  // Find columns by heading, so their order in the sheet does not matter.
  const column = (heading) => {
    const index = headings.findIndex((cell) => key(cell) === key(heading));
    if (index < 0) throw new Error(`The column "${heading}" is missing from the sheet "${sheetName}".`);
    return index;
  };
  const columns = {
    name: column("Company"),
    organisation: column("Organisation type"),
    detail: column("Technology detail"),
    supply: column("Sells machines / makes parts"),
    website: column("Website"),
  };
  const processColumns = Object.keys(PROCESSES).map((code) => [code, column(code)]);

  return rows
    .filter((row) => clean(row[columns.name]))
    .map((row) => {
      const supply = clean(row[columns.supply]);
      const firstWord = (supply.match(/^[a-z]+/i) || [""])[0].toLowerCase();
      return {
        badge,
        name: clean(row[columns.name]),
        organisation: clean(row[columns.organisation]),
        detail: clean(row[columns.detail]),
        supply,
        trade: Object.hasOwn(TRADES, firstWord) ? firstWord : "",
        website: websiteUrl(clean(row[columns.website])),
        processes: processColumns.filter(([, i]) => /\byes\b/i.test(clean(row[i]))).map(([code]) => code),
      };
    });
}

/* ---------- Page ---------- */

const $ = (id) => document.getElementById(id);
const form = $("filters");
let companies = [];
let page = 1;

// Text is always set with textContent, so nothing in the Excel file can run as code.
function el(tag, props = {}, ...children) {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...children);
  return node;
}

function processAbbr(code) {
  return el("abbr", { title: PROCESSES[code][0], textContent: code });
}

function card(company) {
  const source = el("span", { className: "source", textContent: company.badge });
  if (company.badge === "NEW") source.classList.add("source-new");

  const body = el("div", { className: "card-body" }, el("h3", { textContent: company.name }));
  if (company.organisation) body.append(el("p", { className: "org", textContent: company.organisation }));
  if (company.processes.length) {
    body.append(el("ul", { className: "tags" }, ...company.processes.map((code) => el("li", {}, processAbbr(code)))));
  }
  if (company.detail) body.append(el("p", { className: "detail", textContent: company.detail }));
  // Show the full wording only when it says more than the badge does.
  if (key(company.supply) !== company.trade) body.append(el("p", { className: "supply", textContent: company.supply }));
  if (company.website) {
    const link = el("a", { className: "button", href: company.website, target: "_blank", rel: "noopener noreferrer", textContent: "Visit website" });
    link.setAttribute("aria-label", `Visit website: ${company.name} (opens in a new tab)`);
    body.append(link);
  }

  const item = el("li", { className: "card" },
    el("div", { className: "card-band" }, el("span", { textContent: TRADES[company.trade] || "Not stated" }), source),
    body);
  item.dataset.trade = company.trade;
  return item;
}

function filteredCompanies() {
  const search = key($("search").value);
  const trade = $("trade").value;
  const ticked = [...form.querySelectorAll("[name=process]:checked")].map((box) => box.value);
  return companies.filter((company) =>
    key(company.name).includes(search) &&
    (!trade || company.trade === trade) &&
    (!ticked.length || ticked.some((code) => company.processes.includes(code))));
}

// First, last, and the pages around the current one; null marks a gap.
function pageNumbers(total) {
  const numbers = [];
  for (let n = 1; n <= total; n++) {
    if (n === 1 || n === total || Math.abs(n - page) <= 1) numbers.push(n);
    else if (numbers.at(-1) !== null) numbers.push(null);
  }
  // A gap hiding a single page is replaced by that page.
  return numbers.map((n, i) => (n === null && numbers[i + 1] - numbers[i - 1] === 2 ? numbers[i - 1] + 1 : n));
}

function renderPagination(total) {
  const nav = $("pagination");
  nav.hidden = total < 2;
  const button = (label, target, props = {}) => {
    const node = el("button", { type: "button", textContent: label, ...props });
    node.addEventListener("click", () => {
      page = target;
      render();
      $("count").focus({ preventScroll: true });
      $("count").scrollIntoView({ block: "start" });
    });
    return node;
  };
  nav.replaceChildren(
    button("Previous", page - 1, { className: "step", disabled: page === 1 }),
    ...pageNumbers(total).map((n) => {
      if (n === null) return el("span", { textContent: "…" });
      const node = button(String(n), n);
      node.setAttribute("aria-label", `Page ${n}`);
      if (n === page) node.setAttribute("aria-current", "page");
      return node;
    }),
    button("Next", page + 1, { className: "step", disabled: page === total }));
}

function render() {
  const results = filteredCompanies();
  const pages = Math.ceil(results.length / PER_PAGE);
  const start = (page - 1) * PER_PAGE;
  const shown = results.slice(start, start + PER_PAGE);

  $("count").textContent = results.length
    ? `Showing ${start + 1}–${start + shown.length} of ${results.length} ${results.length === 1 ? "company" : "companies"}`
    : "Showing 0 companies";
  $("message").hidden = results.length > 0;
  if (!results.length) $("message").textContent = "No companies match these filters. Try a shorter name, or press Reset to see everyone.";
  $("cards").replaceChildren(...shown.map(card));
  renderPagination(pages);
}

function showError(error) {
  console.error(error);
  $("count").textContent = "The company list could not be loaded";
  $("message").hidden = false;
  $("message").textContent = location.protocol === "file:"
    ? "This page was opened as a file. Browsers only allow the Excel file to be read through a web server: see “Run it on your computer” in README.md."
    : error.message;
}

async function start() {
  for (const [code, [name, description]] of Object.entries(PROCESSES)) {
    $("process-options").append(
      el("label", { title: name }, el("input", { type: "checkbox", name: "process", value: code }), code));
    $("process-guide").append(
      el("div", {}, el("dt", { textContent: `${code}: ${name}` }), el("dd", { textContent: description })));
  }

  try {
    if (!window.XLSX) throw new Error("The Excel reader (SheetJS) could not be downloaded. Check your internet connection and reload the page.");
    const workbook = await fetchWorkbook();
    companies = Object.entries(SHEETS)
      .flatMap(([sheet, badge]) => readSheet(workbook, sheet, badge))
      .sort((a, b) => a.name.localeCompare(b.name, "en-GB", { sensitivity: "base", numeric: true }));
  } catch (error) {
    showError(error);
    return;
  }

  const update = () => { page = 1; render(); };
  form.addEventListener("input", update);
  form.addEventListener("submit", (event) => event.preventDefault());
  form.addEventListener("reset", () => setTimeout(update)); // run after the fields have cleared
  update();
}

start();
