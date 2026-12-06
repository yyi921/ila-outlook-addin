/* iLA mailbox module: everything iLA does to a mailbox, through Microsoft Graph.
   It needs only getToken(), so a server can use the same file later (Automatic mode).

   iLA keeps no storage of its own. Each approved process is one item in the hidden
   mailbox folder iLA > Processes: process.json plus its control files as attachments. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ILAMail = factory();
})(typeof self !== "undefined" ? self : this, function () {
"use strict";

const GRAPH = "https://graph.microsoft.com/v1.0";
const MAX_ATTACH = 3 * 1024 * 1024;   // larger files need an upload session, which iLA does not do yet
/* Stamp left on an email iLA has processed, so it is never run twice by accident. */
const STAMP = "String {6f0c1a52-3b7e-4d21-9a44-7e5b0c9d1f38} Name iLAProcessed";
const FOLDERS = { input: "Input", draft: "Draft", sent: "Sent", filed: "Filed" };
const SENT_FOLDERS = { sentByUser: "Sent by User", sentByIla: "Sent by iLA" };

function b64ToBytes(b64) {
  const bin = atob(b64), out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
function bytesToB64(bytes) {
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}
const enc = encodeURIComponent;

function create(getToken) {
  let folders = null;

  async function graph(method, path, body, headers) {
    const res = await fetch(path.startsWith("http") ? path : GRAPH + path, {
      method,
      headers: Object.assign({ Authorization: "Bearer " + (await getToken()) }, body ? { "Content-Type": "application/json" } : {}, headers || {}),
      body: body ? JSON.stringify(body) : undefined,
    });
    if (res.status === 204) return null;
    let data = null;
    try { data = await res.json(); } catch { /* no JSON body */ }
    if (!res.ok) {
      const e = new Error((data && data.error && data.error.message) || `Mailbox service returned ${res.status}`);
      e.status = res.status;
      throw e;
    }
    return data;
  }
  async function all(path) {
    const out = [];
    for (let next = path; next; ) { const page = await graph("GET", next); out.push(...page.value); next = page["@odata.nextLink"]; }
    return out;
  }

  /* ----- Folders ----- */

  async function children(parentId) {
    return all(`/me/mailFolders/${parentId}/childFolders?includeHiddenFolders=true&$top=100&$select=id,displayName`);
  }
  async function childFolder(parentId, existing, name, hidden) {
    const hit = existing.find((f) => f.displayName.toLowerCase() === name.toLowerCase());
    if (hit) return hit.id;
    try {
      return (await graph("POST", `/me/mailFolders/${parentId}/childFolders`, Object.assign({ displayName: name }, hidden ? { isHidden: true } : {}))).id;
    } catch (e) {
      if (e.status !== 409) throw e;   // another window created it a moment ago
      return (await children(parentId)).find((f) => f.displayName.toLowerCase() === name.toLowerCase()).id;
    }
  }

  /* Creates iLA and its folders the first time; afterwards just finds them. */
  async function ensureFolders() {
    if (folders) return folders;
    const root = await childFolder("msgfolderroot", await children("msgfolderroot"), "iLA");
    const kids = await children(root), out = { root };
    for (const [key, name] of Object.entries(FOLDERS)) out[key] = await childFolder(root, kids, name);
    out.processes = await childFolder(root, kids, "Processes", true);
    const sentKids = await children(out.sent);
    for (const [key, name] of Object.entries(SENT_FOLDERS)) out[key] = await childFolder(out.sent, sentKids, name);
    folders = out;
    return out;
  }

  /* ----- Reading an email ----- */

  async function getEmail(id) {
    const m = await graph("GET",
      `/me/messages/${enc(id)}?$select=id,subject,from,receivedDateTime,body,parentFolderId,internetMessageId` +
      `&$expand=singleValueExtendedProperties($filter=id eq '${STAMP}')`,
      null, { Prefer: 'outlook.body-content-type="text"' });
    const atts = m ? await all(`/me/messages/${enc(id)}/attachments?$select=id,name,size,contentType,isInline`) : [];
    let processed = null;
    try { processed = JSON.parse(((m.singleValueExtendedProperties || [])[0] || {}).value || "null"); } catch { /* unreadable stamp */ }
    return {
      id: m.id, internetMessageId: m.internetMessageId, parentFolderId: m.parentFolderId,
      subject: m.subject || "",
      from: { name: (m.from && m.from.emailAddress.name) || "", address: (m.from && m.from.emailAddress.address) || "" },
      received: m.receivedDateTime || "",
      bodyText: ((m.body && m.body.content) || "").trim(),
      processed,
      attachments: atts
        .filter((a) => !a.isInline && a["@odata.type"] === "#microsoft.graph.fileAttachment")
        .map((a) => {
          let cache = null;
          return { id: a.id, name: a.name, size: a.size, contentType: a.contentType,
            getBytes: () => cache || (cache = graph("GET", `/me/messages/${enc(id)}/attachments/${enc(a.id)}`).then((f) => b64ToBytes(f.contentBytes))) };
        }),
    };
  }

  /* ----- Processes (stored in the mailbox) ----- */

  async function listProcesses() {
    const f = await ensureFolders();
    const items = await all(`/me/mailFolders/${f.processes}/messages?$select=id,subject,lastModifiedDateTime&$expand=attachments&$top=50`);
    const out = [];
    for (const it of items) {
      const files = [];
      for (const a of it.attachments || []) {
        let b64 = a.contentBytes;
        if (!b64) b64 = (await graph("GET", `/me/messages/${enc(it.id)}/attachments/${enc(a.id)}`)).contentBytes;
        files.push({ name: a.name, bytes: b64ToBytes(b64) });
      }
      const def = files.find((x) => x.name === "process.json");
      if (!def) continue;
      try {
        out.push({ id: it.id, recipe: JSON.parse(new TextDecoder().decode(def.bytes)), controlFiles: files.filter((x) => x !== def) });
      } catch { /* a damaged item is skipped rather than breaking the pane */ }
    }
    return out;
  }

  async function saveProcess(recipe, controlFiles, replaceId) {
    const f = await ensureFolders();
    const file = (name, bytes, type) => ({ "@odata.type": "#microsoft.graph.fileAttachment", name, contentType: type, contentBytes: bytesToB64(bytes) });
    const created = await graph("POST", `/me/mailFolders/${f.processes}/messages`, {
      subject: "iLA process: " + recipe.name,
      body: { contentType: "Text", content: "This item stores an iLA process. Delete it from the iLA panel, not here." },
      attachments: [file("process.json", new TextEncoder().encode(JSON.stringify(recipe, null, 2)), "application/json")]
        .concat((controlFiles || []).map((c) => file(c.name, c.bytes, "application/octet-stream"))),
    });
    if (replaceId) await deleteProcess(replaceId);
    return { id: created.id, recipe, controlFiles: controlFiles || [] };
  }

  async function deleteProcess(id) {
    try { await graph("DELETE", `/me/messages/${enc(id)}`); }
    catch (e) { if (e.status !== 404) throw e; }
  }

  /* ----- Finishing a run ----- */

  /* Saves a reply to the email as a draft in iLA > Draft, with the files attached. Never sends.
     `to` (a list of addresses) replaces the sender as the recipient; empty leaves it a plain reply. */
  async function createDraftReply(emailId, bodyText, files, to) {
    const f = await ensureFolders();
    for (const x of files) if (x.bytes.length > MAX_ATTACH) throw new Error(`${x.filename} is over 3 MB, which iLA cannot attach yet.`);
    const draft = await graph("POST", `/me/messages/${enc(emailId)}/createReply`, bodyText ? { comment: bodyText } : {});
    try {
      if (to && to.length) {
        await graph("PATCH", `/me/messages/${enc(draft.id)}`, { toRecipients: to.map((address) => ({ emailAddress: { address } })), ccRecipients: [] });
      }
      for (const x of files) {
        await graph("POST", `/me/messages/${enc(draft.id)}/attachments`, {
          "@odata.type": "#microsoft.graph.fileAttachment", name: x.filename, contentType: x.mime, contentBytes: bytesToB64(x.bytes),
        });
      }
      return (await graph("POST", `/me/messages/${enc(draft.id)}/move`, { destinationId: f.draft })).id;
    } catch (e) {
      try { await graph("DELETE", `/me/messages/${enc(draft.id)}`); } catch { /* leave the half-made draft */ }
      throw e;
    }
  }

  /* Stamps the email as processed and moves it to iLA > Filed. */
  async function fileEmail(emailId, stamp) {
    const f = await ensureFolders();
    await graph("PATCH", `/me/messages/${enc(emailId)}`, { singleValueExtendedProperties: [{ id: STAMP, value: JSON.stringify(stamp) }] });
    return (await graph("POST", `/me/messages/${enc(emailId)}/move`, { destinationId: f.filed })).id;
  }

  return { ensureFolders, getEmail, listProcesses, saveProcess, deleteProcess, createDraftReply, fileEmail };
}

return { create, b64ToBytes, bytesToB64, STAMP };
});
