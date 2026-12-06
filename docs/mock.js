/* Stand-in mailbox used when the pane is opened in a browser instead of Outlook.
   It has the same functions as mail.js and keeps everything in memory, so Teach,
   Approve and Run can be tried on files picked from disk. Nothing leaves the page. */
(function () {
"use strict";
function create() {
  const processes = [];
  const log = [];
  let n = 0;
  return {
    log,
    ensureFolders: async () => ({ root: "ila" }),
    getEmail: async () => { throw new Error("No mailbox outside Outlook."); },
    listProcesses: async () => processes.slice(),
    saveProcess: async (recipe, controlFiles, replaceId) => {
      const p = { id: "p" + ++n, recipe, controlFiles: controlFiles || [] };
      const i = processes.findIndex((x) => x.id === replaceId);
      if (i >= 0) processes.splice(i, 1, p); else processes.push(p);
      return p;
    },
    deleteProcess: async (id) => { const i = processes.findIndex((x) => x.id === id); if (i >= 0) processes.splice(i, 1); },
    createDraftReply: async (emailId, body, files, to) => { log.push({ draft: body, to: to || [], files: files.map((f) => f.filename) }); return "draft" + ++n; },
    fileEmail: async (emailId, stamp) => { log.push({ filed: emailId, stamp }); return emailId; },
  };
}
window.ILAMock = { create };
})();
