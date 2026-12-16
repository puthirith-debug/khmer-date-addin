// Khmer Date - weekly public-holiday check (GitHub Action of the public repository).
// Runs inside a checkout of the gh-pages branch (the website). For this year and next year it compares
// the published list (holidays.json, or the built-in rules of khmer-calendar.js for a year not in it)
// with two independent sources:
//   - Google's public "Holidays in Cambodia" calendar (ICS)
//   - Nager.Date (https://date.nager.at), which also gives the Khmer names
// A day off that BOTH sources add, or that BOTH complete lists drop, is applied to holidays.json and
// holidays.txt (the workflow commits them, GitHub Pages publishes them, the add-ins read them within a week).
// A difference only one source shows is not applied: it is reported in an Issue for a person to check.
// Usage: node holiday-watch.js [--dry-run]       env: GITHUB_TOKEN, GITHUB_REPOSITORY (for Issues)
"use strict";
const fs = require("fs");
const path = require("path");

const DRY = process.argv.includes("--dry-run");
const site = process.cwd();
const K = require(path.join(site, "khmer-calendar.js"));
const GOOGLE = "https://calendar.google.com/calendar/ical/en.kh%23holiday%40group.v.calendar.google.com/public/basic.ics";
const NAGER = (y) => `https://date.nager.at/api/v3/PublicHolidays/${y}/KH`;
const COMPLETE = 18;   // fewer days off than this = the lunar holidays of that year are not announced yet

const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;

async function get(url) {
  const r = await fetch(url, { headers: { "User-Agent": "khmer-date-holiday-watch" } });
  if (!r.ok) throw new Error(`${url}: HTTP ${r.status}`);
  return r.text();
}

async function google() {
  const out = {};
  for (const ev of (await get(GOOGLE)).split("BEGIN:VEVENT").slice(1)) {
    if (!/Public holiday/i.test(ev)) continue;   // skip observances
    const d = (ev.match(/DTSTART;VALUE=DATE:(\d{4})(\d{2})(\d{2})/) || []).slice(1);
    const name = ((ev.match(/SUMMARY:(.*)/) || [])[1] || "").trim();
    if (d.length === 3) (out[d[0]] = out[d[0]] || new Map()).set(d.join("-"), name);
  }
  return out;
}

async function nager(y) {
  const m = new Map();
  for (const h of JSON.parse(await get(NAGER(y)))) if ((h.types || []).includes("Public")) m.set(h.date, h.localName || h.name);
  return m;
}

function toText(data) {
  const lines = [`#updated ${data.updated}`];
  for (const y of Object.keys(data.years).sort()) {
    lines.push(`#year ${y}`);
    for (const [date, name, off] of data.years[y]) lines.push(`${date}|${off ? 1 : 0}|${name}`);
  }
  return lines.join("\r\n") + "\r\n";
}
function toJson(data) {
  const years = Object.keys(data.years).sort().map((y) =>
    `  "${y}": [\n` + data.years[y].map((h) => "   " + JSON.stringify(h)).join(",\n") + "\n  ]");
  return `{\n "updated": ${JSON.stringify(data.updated)},\n "source": ${JSON.stringify(data.source)},\n "years": {\n${years.join(",\n")}\n }\n}\n`;
}

async function issue(title, body) {
  const repo = process.env.GITHUB_REPOSITORY, token = process.env.GITHUB_TOKEN;
  if (DRY || !repo || !token) { console.log(`\n[issue] ${title}\n${body}`); return; }
  const api = (p, opt = {}) => fetch(`https://api.github.com/repos/${repo}${p}`, { ...opt,
    headers: { Authorization: `Bearer ${token}`, Accept: "application/vnd.github+json", "User-Agent": "khmer-date-holiday-watch" } });
  const open = await (await api("/issues?state=open&per_page=100")).json();
  if (Array.isArray(open) && open.some((i) => i.title === title)) { console.log("issue already open:", title); return; }
  const r = await api("/issues", { method: "POST", body: JSON.stringify({ title, body }) });
  console.log("issue", r.status, title);
}

(async () => {
  const file = path.join(site, "holidays.json");
  const data = fs.existsSync(file) ? JSON.parse(fs.readFileSync(file, "utf8")) : { updated: "", source: "", years: {} };
  const g = await google();
  const thisYear = new Date().getFullYear();
  let changed = false;

  for (const y of [thisYear, thisYear + 1]) {
    const n = await nager(y).catch((e) => { console.log("Nager.Date:", e.message); return new Map(); });
    const G = g[y] || new Map();
    const list = data.years[y] ? data.years[y].map((h) => h.slice()) : K.ruleHolidays(y).map((h) => [iso(h.date), h.name, h.dayOff ? 1 : 0]);
    const off = new Set(list.filter((h) => h[2]).map((h) => h[0]));
    const gFull = G.size >= COMPLETE, nFull = n.size >= COMPLETE;

    const add = [...G.keys()].filter((d) => n.has(d) && !off.has(d));
    const drop = gFull && nFull ? [...off].filter((d) => !G.has(d) && !n.has(d)) : [];
    const doubt = [];
    for (const [d, name] of G) if (!off.has(d) && !n.has(d)) doubt.push(`${d} ${name}: only Google lists it`);
    for (const [d, name] of n) if (!off.has(d) && !G.has(d)) doubt.push(`${d} ${name}: only Nager.Date lists it`);
    if (gFull) for (const d of off) if (!G.has(d) && n.has(d)) doubt.push(`${d} ${list.find((h) => h[0] === d)[1]}: Google no longer lists it`);
    // Nager.Date leaves Visak Bochea out and fills past years with today's list, so "only Google" removals are ignored.

    console.log(`${y}: published ${off.size} days off, Google ${G.size}, Nager.Date ${n.size}; add ${add.length}, drop ${drop.length}, unsure ${doubt.length}`);
    const lines = [];
    if (add.length || drop.length) {
      for (const d of add) {
        const h = list.find((x) => x[0] === d);
        if (h) h[2] = 1; else list.push([d, n.get(d), 1]);
        lines.push(`- ➕ ${d} ${n.get(d)} (${G.get(d)})`);
      }
      for (const d of drop) {
        const [gone] = list.splice(list.findIndex((x) => x[0] === d), 1);
        lines.push(`- ➖ ${d} ${gone[1]}`);
      }
      list.sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
      data.years[y] = list;
      changed = true;
      await issue(`ថ្ងៃឈប់សម្រាក ${y}: បានធ្វើបច្ចុប្បន្នភាព (holidays ${y} updated)`,
        `Google និង Nager.Date ទាំងពីរយល់ស្រប ដូច្នេះ holidays.json ត្រូវបានកែដោយស្វ័យប្រវត្តិ៖\n\n${lines.join("\n")}\n\n` +
        `សូមពិនិត្យជាមួយអនុក្រឹត្យរបស់រាជរដ្ឋាភិបាល។ បើខុស សូមកែ holidays.json ក្នុង branch gh-pages។`);
    }
    if (doubt.length) {
      await issue(`ថ្ងៃឈប់សម្រាក ${y}: សូមពិនិត្យ (holidays ${y} need a check)`,
        `ប្រភពទាំងពីរមិនយល់ស្របគ្នា ដូច្នេះមិនបានកែអ្វីទេ៖\n\n${doubt.map((x) => "- " + x).join("\n")}\n\n` +
        `បើត្រឹមត្រូវ សូមកែ holidays.json ក្នុង branch gh-pages (ទម្រង់៖ ["YYYY-MM-DD","ឈ្មោះ",1])។ ` +
        `Add-in ទាំងអស់នឹងអានវាក្នុងរយៈពេលមួយសប្ដាហ៍។`);
    }
  }

  if (changed && !DRY) {
    data.updated = iso(new Date());
    data.source = "holiday-watch: Google + Nager.Date";
    fs.writeFileSync(file, toJson(data));
    console.log("holidays.json updated");
  }
  // The offline add-ins read holidays.txt: rebuild it from holidays.json, also after a hand edit of the json.
  const txt = path.join(site, "holidays.txt");
  if (!DRY && Object.keys(data.years).length && (!fs.existsSync(txt) || fs.readFileSync(txt, "utf8") !== toText(data))) {
    fs.writeFileSync(txt, toText(data));
    console.log("holidays.txt rebuilt");
  }
})().catch((e) => { console.error(e); process.exit(1); });
