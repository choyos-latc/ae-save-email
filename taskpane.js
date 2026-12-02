/* AE Team - Save to Commercial Info
 * Phase 1: form + file name + row preview (no saving yet).
 * Phase 2 will replace previewSave() with the real upload via Microsoft Graph.
 */

// ---- Lists (edit here; everyone gets the change automatically) ----
const PUMP_MODELS = [
  "L2NG", "L2NT", "L2MG", "L2NE", "L2ME",
  "L3NG", "L3HF", "L3HG", "L3HE", "L3MF", "L3MG", "L3ME",
  "L3VF", "L3VG", "L3VE", "L3UF", "L3UG", "L3UE",
  "L4NG", "L4MG", "L4HG", "L4NC",
  "Hyper 3", "Hyper 2"
];

const MATERIAL_FIELDS = [
  ["casing", "Casing"],
  ["liner", "Liner"],
  ["spindles", "Spindles"],
  ["coating", "Coating"],
  ["cover", "Cover"],
  ["bearingHousing", "Bearing Housing"],
  ["sealingHousing", "Sealing Housing"],
  ["oRing", "O-Ring"],
  ["bearingBushes", "Bearing Bushes"]
];

// Column order of the Excel sheet (used to build the row)
const EXCEL_COLUMNS = [
  ["crm", "CRM #"], ["icCrm", "IC-CRM#"], ["scope", "Scope"], ["type", "Type"],
  ["designation", "Designation"], ["size", "Size"],
  ...MATERIAL_FIELDS,
  ["mechSeal", "Mechanical seal"], ["price", "Price"], ["crry", "Crry"],
  ["date", "Date"], ["comments", "Comments"],
  ["savedBy", "Saved by"], ["subject", "Email subject"], ["fileName", "File"]
];

const $ = (id) => document.getElementById(id);
let mail = { subject: "", from: "", received: null, user: "" };

Office.onReady(() => {
  buildForm();
  loadMailInfo();

  // Refresh when the user selects another email with the pane pinned/open
  if (Office.context.mailbox.addHandlerAsync && Office.EventType.ItemChanged) {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
      $("form").reset();
      $("result").hidden = true;
      loadMailInfo();
    });
  }
});

function buildForm() {
  const typeSel = $("type");
  typeSel.innerHTML = '<option value="">—</option>' +
    PUMP_MODELS.map((m) => `<option>${m}</option>`).join("");

  $("materials").innerHTML = MATERIAL_FIELDS
    .map(([id, label]) => `<label>${label}<input id="${id}"></label>`)
    .join("");

  $("form").addEventListener("input", updateFileName);
  $("form").addEventListener("change", updateFileName);
  $("form").addEventListener("submit", onSave);
}

function loadMailInfo() {
  const item = Office.context.mailbox.item;
  if (!item) {
    $("mailInfo").textContent = "Select an email first.";
    return;
  }
  mail.subject = item.subject || "";
  mail.from = item.from ? `${item.from.displayName} <${item.from.emailAddress}>` : "";
  mail.received = item.dateTimeCreated || null;
  mail.user = Office.context.mailbox.userProfile.displayName || "";

  $("mailInfo").innerHTML =
    `<b>${escapeHtml(mail.subject || "(no subject)")}</b><br>` +
    `${escapeHtml(mail.from)}` +
    (mail.received ? `<br>${mail.received.toLocaleString()}` : "");

  prefillFromSubject(mail.subject);
  updateFileName();
}

// Try to detect CRM # and pump model from the subject
function prefillFromSubject(subject) {
  const crm = subject.match(/CRM[\s_-]?(\d{2})[\s_-]?(\d{3,5})/i);
  if (crm) $("crm").value = `CRM-${crm[1]}-${crm[2]}`;

  const upper = subject.toUpperCase();
  const model = [...PUMP_MODELS]
    .sort((a, b) => b.length - a.length)
    .find((m) => upper.includes(m.toUpperCase()));
  if (model) $("type").value = model;
}

function getValues() {
  const v = {};
  EXCEL_COLUMNS.forEach(([id]) => {
    const el = $(id);
    if (el) v[id] = el.value.trim();
  });
  v.date = new Date().toISOString().slice(0, 10);
  v.savedBy = mail.user;
  v.subject = mail.subject;
  v.fileName = buildFileName(v);
  return v;
}

function cleanPart(s) {
  return (s || "").replace(/[\\/:*?"<>|#%]/g, "").replace(/\s+/g, "").trim();
}

// Same convention as the existing files: CRM-26-XXXX-L3HG-125.eml
function buildFileName(v) {
  const parts = [cleanPart(v.crm), cleanPart(v.type), cleanPart(v.size)].filter(Boolean);
  return parts.length ? parts.join("-") + ".eml" : "";
}

function updateFileName() {
  $("fileName").textContent = buildFileName(getValues()) || "—";
}

function validate() {
  let ok = true;
  ["crm", "type", "size"].forEach((id) => {
    const el = $(id);
    const bad = !el.value.trim();
    el.classList.toggle("invalid", bad);
    if (bad) ok = false;
  });
  return ok;
}

async function onSave(e) {
  e.preventDefault();
  if (!validate()) {
    showResult("err", "Please fill in CRM #, Type and Size.");
    return;
  }
  const btn = $("saveBtn");
  btn.disabled = true;
  try {
    const values = getValues();
    await previewSave(values);
  } catch (err) {
    showResult("err", "Error: " + escapeHtml(err.message || String(err)));
  } finally {
    btn.disabled = false;
  }
}

// Phase 1: show what would be saved. Phase 2 replaces this with Graph upload + Excel row.
async function previewSave(v) {
  const rows = EXCEL_COLUMNS
    .filter(([id]) => v[id])
    .map(([id, label]) => `<tr><td>${label}</td><td>${escapeHtml(v[id])}</td></tr>`)
    .join("");
  showResult("ok",
    `<b>Test mode (Phase 1):</b> nothing has been saved yet.<br>` +
    `The email would be saved as <code>${escapeHtml(v.fileName)}</code> in ` +
    `<i>AE Team / 01 Commercial Info</i>, and this row would be added to the Excel:` +
    `<table>${rows}</table>`);
}

function showResult(kind, html) {
  const r = $("result");
  r.className = "result " + kind;
  r.innerHTML = html;
  r.hidden = false;
  r.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
