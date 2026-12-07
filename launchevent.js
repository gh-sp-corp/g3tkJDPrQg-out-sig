/*
 * Company signature – event-based Outlook add-in.
 * Runs on every new mail / reply / forward and inserts the signature.
 *
 * Rules for this file (classic Outlook on Windows):
 *  - single file, no imports/modules, no bundler needed
 *  - Office.onReady() does NOT run there, so all logic lives in the handler
 *  - fetch() needs absolute URLs
 */

// ---------- CONFIG ----------
const CONFIG = {
  // Optional per-user data (job title, phone, ...). Set to null to use only name + email.
  userDataUrl: "https://gh-sp-corp.github.io/g3tkJDPrQg-out-sig/users.json",
  logoUrl: "https://gh-sp-corp.github.io/g3tkJDPrQg-out-sig/assets/logo.png",
  company: "Your Company AG",
  address: "Musterstrasse 1, 8000 Zürich",
  website: "https://www.example.ch",
  disclaimer: "", // e.g. legal text, keep short
};
// ----------------------------

function esc(s) {
  return String(s || "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])
  );
}

function buildFullSignature(u) {
  const line = (label, value) =>
    value ? `<div>${label ? esc(label) + " " : ""}${esc(value)}</div>` : "";
  return `
<table cellpadding="0" cellspacing="0" style="font-family:Arial,sans-serif;font-size:10pt;color:#333;margin-top:12px;">
  <tr>
    <td style="padding-right:12px;vertical-align:top;">
      <img src="${esc(CONFIG.logoUrl)}" alt="${esc(CONFIG.company)}" width="80" style="display:block;border:0;">
    </td>
    <td style="vertical-align:top;border-left:2px solid #ccc;padding-left:12px;">
      <div style="font-weight:bold;font-size:11pt;">${esc(u.displayName)}</div>
      ${line("", u.jobTitle)}
      ${line("", u.department)}
      <div style="margin-top:6px;">${esc(CONFIG.company)}</div>
      ${line("", CONFIG.address)}
      ${line("T", u.phone)}
      ${line("M", u.mobile)}
      <div><a href="mailto:${esc(u.email)}" style="color:#0563c1;">${esc(u.email)}</a></div>
      <div><a href="${esc(CONFIG.website)}" style="color:#0563c1;">${esc(CONFIG.website.replace(/^https?:\/\//, ""))}</a></div>
    </td>
  </tr>
</table>
${CONFIG.disclaimer ? `<div style="font-family:Arial,sans-serif;font-size:8pt;color:#888;margin-top:8px;">${esc(CONFIG.disclaimer)}</div>` : ""}`;
}

function buildReplySignature(u) {
  // Short version for replies/forwards
  return `
<div style="font-family:Arial,sans-serif;font-size:10pt;color:#333;margin-top:12px;">
  <b>${esc(u.displayName)}</b>${u.jobTitle ? " | " + esc(u.jobTitle) : ""}<br>
  ${esc(CONFIG.company)}${u.phone ? " | T " + esc(u.phone) : ""}
</div>`;
}

async function loadUser(email, displayName) {
  const base = { displayName: displayName, email: email };
  if (!CONFIG.userDataUrl) return base;
  try {
    const res = await fetch(CONFIG.userDataUrl, { cache: "no-cache" });
    if (!res.ok) return base;
    const all = await res.json(); // { "user@domain": { jobTitle, department, phone, mobile, displayName } }
    const u = all[email.toLowerCase()];
    return u ? Object.assign(base, u) : base;
  } catch (e) {
    console.log("user data fetch failed: " + e);
    return base;
  }
}

function getComposeType(item) {
  // Mailbox 1.10: "newMail" | "reply" | "forward". Fallback: treat as new mail.
  return new Promise((resolve) => {
    if (typeof item.getComposeTypeAsync !== "function") return resolve("newMail");
    item.getComposeTypeAsync((r) =>
      resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value.composeType : "newMail")
    );
  });
}

function getFrom(item) {
  return new Promise((resolve) => {
    const p = Office.context.mailbox.userProfile;
    const fallback = { emailAddress: p.emailAddress, displayName: p.displayName };
    if (!item.from || typeof item.from.getAsync !== "function") return resolve(fallback);
    item.from.getAsync((r) =>
      resolve(r.status === Office.AsyncResultStatus.Succeeded && r.value ? r.value : fallback)
    );
  });
}

function onNewMessageComposeHandler(event) {
  const item = Office.context.mailbox.item;

  (async () => {
    // Stop Outlook from also inserting the user's own (roaming/local) signature
    if (typeof item.disableClientSignatureAsync === "function") {
      await new Promise((r) => item.disableClientSignatureAsync(() => r()));
    }

    const from = await getFrom(item);
    const user = await loadUser(from.emailAddress, from.displayName);
    const composeType = await getComposeType(item);
    const html = composeType === "newMail" ? buildFullSignature(user) : buildReplySignature(user);

    await new Promise((r) =>
      item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, (res) => {
        if (res.status === Office.AsyncResultStatus.Failed) console.log(res.error.message);
        r();
      })
    );
  })()
    .catch((e) => console.log(e))
    .finally(() => event.completed());
}

// Mobile + web need onReady; classic Windows ignores it (harmless).
Office.onReady();
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
