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
    // only form fields (inputs/selects/textareas) have .value; skip e.g. the <code id="fileName">
    if (el && typeof el.value === "string") v[id] = el.value.trim();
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

// Same convention as the existing files: CRM-26-XXXX-L3HG-125
// plus the email's received date/time so several emails of the same CRM don't overwrite each other:
// CRM-26-1234-L3HG-125 - 2026-12-02 1540.eml
function buildFileName(v) {
  const parts = [cleanPart(v.crm), cleanPart(v.type), cleanPart(v.size)].filter(Boolean);
  if (!parts.length) return "";
  return parts.join("-") + " - " + stamp(mail.received || new Date()) + ".eml";
}

function stamp(d) {
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}${p(d.getMinutes())}`;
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
    sendToAeTeam(values);
  } catch (err) {
    showResult("err", "Error: " + escapeHtml(err.message || String(err)));
  } finally {
    btn.disabled = false;
  }
}

// Option B: open a new email to the ae-team shared mailbox with the original email attached
// and the form data encoded in the body. A Power Automate flow picks it up, saves the
// attachment to SharePoint with fileName and adds the Excel row.
const AE_MAILBOX = "ae-team@leistritzcorp.com";
const SUBJECT_TAG = "[AE-SAVE]";

function toBase64Utf8(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = "";
  bytes.forEach((b) => { bin += String.fromCharCode(b); });
  return btoa(bin);
}

function sendToAeTeam(v) {
  const item = Office.context.mailbox.item;
  if (!Office.context.requirements.isSetSupported("Mailbox", "1.6")) {
    throw new Error("This Outlook version is too old for this button (needs Mailbox 1.6).");
  }

  const payload = { ...v, origFrom: mail.from, origReceived: mail.received ? mail.received.toISOString() : "" };
  const encoded = toBase64Utf8(JSON.stringify(payload));

  const rows = EXCEL_COLUMNS
    .filter(([id]) => v[id])
    .map(([id, label]) => `<tr><td style="padding:2px 8px;font-weight:bold">${label}</td><td style="padding:2px 8px">${escapeHtml(v[id])}</td></tr>`)
    .join("");

  const htmlBody =
    `<p>Saved with <b>Save to Commercial Info</b>. Just press <b>Send</b>.</p>` +
    `<table style="border-collapse:collapse;font-family:Segoe UI,Arial;font-size:12px">${rows}</table>` +
    `<p style="color:#999;font-size:9px">AESAVE:${encoded}:END</p>`;

  const attachName = (cleanPart(mail.subject) || "email").slice(0, 80);

  Office.context.mailbox.displayNewMessageForm({
    toRecipients: [AE_MAILBOX],
    subject: `${SUBJECT_TAG} ${v.fileName.replace(/\.eml$/, "")}`,
    htmlBody: htmlBody,
    attachments: [{ type: "item", itemId: item.itemId, name: attachName }]
  });

  showResult("ok",
    `A new email to <b>ae-team</b> was opened with this email attached.<br>` +
    `<b>Press Send</b> in that window. In a few minutes it will be saved as ` +
    `<code>${escapeHtml(v.fileName)}</code> and logged in the Excel.`);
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
