/* iLA add-in settings. Nothing here is secret (an Entra client ID is public). */
window.ILA_CONFIG = {
  // Entra app registration (Application/client ID). It lets the add-in work in the
  // signed-in user's mailbox (Mail.ReadWrite) and call the teaching service.
  // Setup steps are in README.md.
  clientId: "22e933ba-182d-467f-a318-8f1ac9d5a222",

  // Base URL of the teaching service (the Azure Function in /api), without a trailing
  // slash, for example "https://ila-api.azurewebsites.net/api". Leave empty and
  // saved processes still run; only Teach is unavailable.
  apiBase: "https://ila-api-bahubpdjh8abdqdf.australiaeast-01.azurewebsites.net/api",
};
