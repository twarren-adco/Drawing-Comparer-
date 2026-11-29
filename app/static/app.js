"use strict";

const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

const state = { files: { old: [], new: [] }, jobId: null, job: null, timer: null };

// ---------------------------------------------------------------- setup
async function init() {
  try {
    const cfg = await (await fetch("api/config")).json();
    const b = $("#ai-banner");
    b.classList.remove("hidden");
    if (cfg.ai_enabled) {
      b.textContent = "AI review is on: each sheet pair is reviewed in detail by Claude, alongside the exact text and linework comparison.";
    } else {
      b.classList.add("warn");
      b.textContent = "AI review is not configured on this server (no Anthropic API key). Comparisons will use text and linework differences only.";
    }
  } catch (e) { /* server will report errors later */ }

  for (const drop of $$(".drop")) setupDrop(drop);
  $("#btn-upload").addEventListener("click", upload);
  $("#btn-run").addEventListener("click", runComparison);
  $("#btn-reset").addEventListener("click", () => location.reload());
  $("#btn-new").addEventListener("click", () => { history.replaceState(null, "", location.pathname); location.reload(); });

  const fromHash = location.hash.replace("#job=", "");
  if (/^[a-f0-9]{32}$/.test(fromHash)) { state.jobId = fromHash; poll(); }
}

function setupDrop(drop) {
  const pack = drop.dataset.pack;
  const input = $("input[type=file]", drop);
  $(".link", drop).addEventListener("click", () => input.click());
  drop.addEventListener("click", (e) => { if (e.target === drop) input.click(); });
  input.addEventListener("change", () => { addFiles(pack, input.files); input.value = ""; });
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => addFiles(pack, e.dataTransfer.files));
}

function addFiles(pack, list) {
  for (const f of list) {
    if (!/\.pdf$/i.test(f.name)) { alert(`${f.name} is not a PDF.`); continue; }
    if (!state.files[pack].some((x) => x.name === f.name && x.size === f.size)) state.files[pack].push(f);
  }
  state.files[pack].sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
  renderFiles(pack);
}

function renderFiles(pack) {
  const drop = $(`#drop-${pack}`);
  const ul = $(".files", drop);
  ul.innerHTML = state.files[pack].map((f, i) =>
    `<li><span>${esc(f.name)} <small>(${(f.size / 1048576).toFixed(1)} MB)</small></span><button data-i="${i}" title="Remove">✕</button></li>`).join("");
  $$("button", ul).forEach((b) => b.addEventListener("click", () => { state.files[pack].splice(+b.dataset.i, 1); renderFiles(pack); }));
  drop.classList.toggle("has", state.files[pack].length > 0);
  $("#btn-upload").disabled = !(state.files.old.length && state.files.new.length);
}

function setStep(n) {
  $$("#steps li").forEach((li) => {
    const s = +li.dataset.step;
    li.classList.toggle("active", s === n);
    li.classList.toggle("done", s < n);
  });
  ["#step1", "#step2", "#step3", "#step4"].forEach((id, i) => $(id).classList.toggle("hidden", i + 1 !== n));
}

// ---------------------------------------------------------------- upload
async function upload() {
  const btn = $("#btn-upload");
  btn.disabled = true;
  btn.textContent = "Uploading…";
  const fd = new FormData();
  const project = {};
  $$("#step1 [name]").forEach((el) => { if (el.value.trim()) project[el.name] = el.value.trim(); });
  fd.append("project", JSON.stringify(project));
  state.files.old.forEach((f) => fd.append("old_files", f));
  state.files.new.forEach((f) => fd.append("new_files", f));
  try {
    const r = await fetch("api/jobs", { method: "POST", body: fd });
    if (!r.ok) throw new Error((await r.json()).detail || r.statusText);
    state.jobId = (await r.json()).id;
    location.hash = `job=${state.jobId}`;
    setStep(3);
    $("#progress-title").textContent = "Reading drawing packs";
    poll();
  } catch (e) {
    alert(`Upload failed: ${e.message}`);
    btn.disabled = false;
    btn.textContent = "Read packs";
  }
}

// ---------------------------------------------------------------- polling
async function poll() {
  clearTimeout(state.timer);
  try {
    const r = await fetch(`api/jobs/${state.jobId}`);
    if (!r.ok) throw new Error("Job not found");
    const job = await r.json();
    state.job = job;
    render(job);
    if (!["review", "complete", "error"].includes(job.stage)) state.timer = setTimeout(poll, 1500);
  } catch (e) {
    showError(e.message);
  }
}

const STAGES = {
  queued: "Queued", ingesting: "Splitting packs into sheets and reading title blocks",
  comparing: "Reviewing and comparing each sheet", summarising: "Writing the executive summary",
  reporting: "Building the ADCO report",
};

function render(job) {
  if (job.stage === "error") return showError(job.error || "Unknown error");
  if (job.stage === "review") { if (!$("#pair-table tbody").children.length) renderPairs(job); setStep(2); return; }
  if (job.stage === "complete") { setStep(4); renderResults(job); return; }
  setStep(3);
  $("#progress-title").textContent = job.stage === "ingesting" || job.stage === "queued" ? "Reading drawing packs" : "Comparing drawings";
  $("#progress-bar").style.width = `${Math.round((job.progress || 0) * 100)}%`;
  $("#progress-stage").textContent = `${STAGES[job.stage] || job.stage}…  ${Math.round((job.progress || 0) * 100)}%`;
  const log = $("#log");
  log.textContent = job.log.map((l) => `${l.t}  ${l.msg}`).join("\n");
  log.scrollTop = log.scrollHeight;
}

function showError(msg) {
  ["#step1", "#step2", "#step3", "#step4"].forEach((id) => $(id).classList.add("hidden"));
  $("#error").classList.remove("hidden");
  $("#error-msg").textContent = msg;
}

// ---------------------------------------------------------------- matching
function sheetLabel(s) {
  return `${s.drawing_no || "(no number)"}  rev ${s.revision || "?"}  ${s.title ? "– " + s.title : ""}  [${s.file_name} p${s.page_no + 1}]`;
}

function renderPairs(job) {
  const tbody = $("#pair-table tbody");
  const opts = (pack) => `<option value="">— none —</option>` + job.sheets[pack]
    .map((s) => `<option value="${s.key}">${esc(sheetLabel(s))}</option>`).join("");
  const sheetCell = (pack, key) => {
    const s = key ? job.sheets[pack][+key.split(":")[1]] : null;
    return `<div class="sheet-cell">
      ${s ? `<img class="thumb" src="api/jobs/${job.id}/thumb/${pack}/${s.index}" alt="">` : `<div class="thumb"></div>`}
      <div class="sheet-meta">
        <select data-pack="${pack}">${opts(pack)}</select>
        ${s ? `<div class="inline"><input class="dn" data-key="${s.key}" data-f="drawing_no" value="${esc(s.drawing_no)}" placeholder="Drawing no.">
               <input class="rv" data-key="${s.key}" data-f="revision" value="${esc(s.revision)}" placeholder="Rev"></div>` : ""}
      </div></div>`;
  };
  tbody.innerHTML = job.pairs.map((p) => {
    const kind = p.old && p.new ? "ok" : p.new ? "new" : "gone";
    const label = { ok: "Matched", new: "New", gone: "Withdrawn" }[kind];
    return `<tr data-id="${p.id}">
      <td><span class="pill ${kind}">${label}</span></td>
      <td>${sheetCell("old", p.old)}</td><td>→</td><td>${sheetCell("new", p.new)}</td>
      <td>${esc(p.basis)}</td></tr>`;
  }).join("");
  job.pairs.forEach((p, i) => {
    const row = tbody.children[i];
    $('select[data-pack="old"]', row).value = p.old || "";
    $('select[data-pack="new"]', row).value = p.new || "";
  });
  $$("select", tbody).forEach((sel) => sel.addEventListener("change", onPairChange));
  $$("img.thumb", tbody).forEach(zoomable);
}

function onPairChange(e) {
  const sel = e.target;
  const pack = sel.dataset.pack;
  const value = sel.value;
  // A sheet can only be used once: clear it from any other row.
  if (value) $$(`#pair-table select[data-pack="${pack}"]`).forEach((o) => { if (o !== sel && o.value === value) o.value = ""; });
  const pairs = collectPairs();
  // Any sheet no longer used becomes its own row so nothing is lost.
  const used = new Set(pairs.flatMap((p) => [p.old, p.new]).filter(Boolean));
  for (const pk of ["old", "new"]) for (const s of state.job.sheets[pk]) if (!used.has(s.key)) pairs.push({ old: pk === "old" ? s.key : null, new: pk === "new" ? s.key : null, basis: "manual" });
  state.job.pairs = pairs.filter((p) => p.old || p.new).map((p, i) => ({ ...p, id: `P${String(i + 1).padStart(3, "0")}` }));
  saveSheetEdits();
  renderPairs(state.job);
}

function collectPairs() {
  return $$("#pair-table tbody tr").map((tr) => ({
    old: $('select[data-pack="old"]', tr).value || null,
    new: $('select[data-pack="new"]', tr).value || null,
    basis: "manual",
  }));
}

function saveSheetEdits() {
  $$("#pair-table input[data-key]").forEach((inp) => {
    const [pack, idx] = inp.dataset.key.split(":");
    state.job.sheets[pack][+idx][inp.dataset.f] = inp.value.trim();
  });
}

async function runComparison() {
  const btn = $("#btn-run");
  btn.disabled = true;
  saveSheetEdits();
  const sheets = {};
  $$("#pair-table input[data-key]").forEach((inp) => {
    (sheets[inp.dataset.key] ||= {})[inp.dataset.f] = inp.value.trim();
  });
  const pairs = collectPairs();
  try {
    let r = await fetch(`api/jobs/${state.jobId}/pairs`, {
      method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ pairs, sheets }),
    });
    if (!r.ok) throw new Error((await r.json()).detail);
    r = await fetch(`api/jobs/${state.jobId}/run`, { method: "POST" });
    if (!r.ok) throw new Error((await r.json()).detail);
    setStep(3);
    poll();
  } catch (e) {
    alert(`Could not start: ${e.message}`);
    btn.disabled = false;
  }
}

// ---------------------------------------------------------------- results
function renderResults(job) {
  if ($("#sheets").dataset.done === job.id) return;
  $("#sheets").dataset.done = job.id;
  $("#dl-docx").href = `api/jobs/${job.id}/report.docx`;
  if (job.has_pdf) { $("#dl-pdf").href = `api/jobs/${job.id}/report.pdf`; $("#dl-pdf").classList.remove("hidden"); }

  const res = job.results;
  const count = (s) => res.filter((r) => r.status === s).length;
  const changes = res.flatMap((r) => (r.review && r.review.changes) || []);
  const high = changes.filter((c) => c.significance === "High").length;
  $("#stats").innerHTML = [
    [res.length, "Sheets compared"], [count("Revised"), "Sheets revised"], [changes.length, "Changes identified"],
    [high, "High significance", "hi"], [count("New"), "New sheets"], [count("Withdrawn"), "Withdrawn sheets"],
  ].map(([n, l, c]) => `<div class="stat ${c || ""}"><b>${n}</b><span>${l}</span></div>`).join("");

  const s = job.summary || {};
  let exec = "";
  if (s.executive_summary) exec += `<h3>Executive summary</h3>` + s.executive_summary.split(/\n+/).map((p) => `<p>${esc(p)}</p>`).join("");
  if (s.key_risks && s.key_risks.length) exec += `<h3>Key risks</h3><ul>${s.key_risks.map((k) => `<li>${esc(k)}</li>`).join("")}</ul>`;
  if (s.recommended_actions && s.recommended_actions.length) exec += `<h3>Recommended actions</h3><ul>${s.recommended_actions.map((k) => `<li>${esc(k)}</li>`).join("")}</ul>`;
  $("#exec").innerHTML = exec;

  const order = { Revised: 0, New: 1, Withdrawn: 2, Error: 3, Unchanged: 4 };
  const sorted = [...res].sort((a, b) => (order[a.status] - order[b.status]) || String(a.drawing_no).localeCompare(String(b.drawing_no), undefined, { numeric: true }));
  $("#sheets").innerHTML = sorted.map((r) => sheetCard(job, r)).join("");
  $$("#sheets img").forEach(zoomable);
}

function sheetCard(job, r) {
  const rv = r.review || {};
  const ch = rv.changes || [];
  const sig = rv.overall_significance || rv.significance || "";
  const head = `<summary><span class="dn">${esc(r.drawing_no || r.pair_id)}</span><span class="tt">${esc(r.title)}</span>
    <span class="rv">Rev ${esc(r.old_rev || "-")} → ${esc(r.new_rev || "-")}</span>
    <span class="pill ${r.status === "Revised" ? "ok" : r.status === "New" ? "new" : "gone"}">${esc(r.status)}${r.status === "Revised" ? ` · ${ch.length}` : ""}</span>
    ${sig ? `<span class="pill ${esc(sig)}">${esc(sig)}</span>` : ""}</summary>`;
  let body = "";
  if (r.error) body += `<p class="hint">Error: ${esc(r.error)}</p>`;
  if (rv.revision_note) body += `<p><b>Consultant revision note:</b> ${esc(rv.revision_note)}</p>`;
  if (rv.summary) body += `<p>${esc(rv.summary)}</p>`;
  if (rv.description) body += `<p>${esc(rv.description)}</p>`;
  if (ch.length) {
    body += `<div class="table-wrap"><table class="changes"><thead><tr><th>Ref</th><th>Location</th><th>Category</th><th>Type</th><th>Description</th><th>Previous</th><th>Revised</th><th>Clouded</th><th>Significance</th></tr></thead><tbody>` +
      ch.map((c, i) => `<tr><td>${String(i + 1).padStart(2, "0")}</td><td>${esc(c.location)}</td><td>${esc(c.category)}</td><td>${esc(c.change_type)}</td>
        <td>${esc(c.description)}</td><td>${esc(c.previous || "-")}</td><td>${esc(c.revised || "-")}</td><td>${esc(c.clouded)}</td>
        <td><span class="pill ${esc(c.significance)}">${esc(c.significance)}</span></td></tr>`).join("") + `</tbody></table></div>`;
  }
  if (r.overlay_small) body += `<h4>Change overlay <small class="hint">(red removed, blue added)</small></h4><img class="overlay" src="api/jobs/${job.id}/image/${r.pair_id}/overlay_small" alt="Overlay">`;
  if (r.crops && Object.keys(r.crops).length) {
    body += `<div class="crops">` + Object.keys(r.crops).map((rid) =>
      `<figure><figcaption>Region ${esc(rid)}</figcaption><img src="api/jobs/${job.id}/image/${r.pair_id}/${esc(rid)}" alt="${esc(rid)}" loading="lazy"></figure>`).join("") + `</div>`;
  }
  if (r.thumb) body += `<img class="overlay" src="api/jobs/${job.id}/image/${r.pair_id}/new" alt="New sheet">`;
  return `<details class="sheet" ${r.status === "Revised" ? "" : ""}>${head}<div class="sheet-body">${body || "<p class='hint'>No differences detected.</p>"}</div></details>`;
}

function zoomable(img) {
  img.addEventListener("click", () => {
    const z = document.createElement("div");
    z.className = "zoom";
    z.innerHTML = `<img src="${img.src}" alt="">`;
    z.addEventListener("click", () => z.remove());
    document.body.appendChild(z);
  });
}

init();
