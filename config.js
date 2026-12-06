// Librarian Search for Outlook: settings. Change switches here, nothing else.
// Plain words: "backend" is where the search goes. "profiles" decide how wide a person may search.
window.LIB_CONFIG = {
  version: "0.2.0",

  // Switch: "librarian" (Cloudflare, today) or "snowflake" (future state, once the account exists).
  backend: "librarian",

  backends: {
    librarian: {
      label: "Volundr librarian",
      url: "https://librarian.wes-544.workers.dev/mcp",
      tool: "ask_librarian",          // falls back to "ask" if the server only has the open-source name
      realmArg: "realm",
    },
    snowflake: {
      label: "Snowflake (LIBRARIAN.CORE)",
      // Fill in the account name and nothing else. Token is pasted once in the add-in (a Snowflake PAT).
      url: "https://<ACCOUNT>.snowflakecomputing.com/api/v2/databases/LIBRARIAN/schemas/CORE/mcp-servers/LIBRARIAN_MCP",
      tool: "ask_librarian",
      realmArg: "realm",
    },
  },

  // Search scopes, narrowest first. "mailOnly" keeps only cards that came from email.
  scopes: [
    { id: "mail",     label: "My mail",       realms: ["decor"], mailOnly: true },
    { id: "decor",    label: "All of Decor",  realms: ["decor"] },
    { id: "company",  label: "Decor + Volundr", realms: ["decor", "volundr"] },
    { id: "all",      label: "Everything",    realms: ["decor", "volundr", "personal", "system"] },
  ],

  // Who may use which scope. The add-in hides scopes a profile can't use.
  // Real enforcement belongs on the server (each person's key only opens their realms);
  // this list is the plan the server side should match.
  profiles: {
    staff:      { label: "Staff",       scopes: ["mail"] },
    manager:    { label: "Manager",     scopes: ["mail", "decor"] },
    exec:       { label: "Exec",        scopes: ["mail", "decor", "company"] },
    superadmin: { label: "Super admin", scopes: ["mail", "decor", "company", "all"] },
  },
  // Mailbox -> profile. Anyone not listed is "staff".
  // Keys are the SHA-256 of the lowercase mailbox address, so no address is published with the add-in.
  people: {
    "32d75838a99afc021775880e2d5d97133377c1d5c4047265a13aa2ce319e82dd": "superadmin",
  },

  // Usage tracking. Every search is already logged by the librarian (asked_by = outlook-addin:<profile>).
  // Switch on usageUrl to also send opens, scope changes and result clicks.
  usage: { on: true, usageUrl: "" },

  resultsPerRealm: 12,

  // Chop this email: files the open email as librarian cards, same format as the test batch.
  chop: {
    on: true,
    realm: "decor",              // whose shelves the cards go on
    cardChars: 1900,             // characters per card body (~450 tokens)
    maxCards: 12,                // longer threads are cut off here
    tags: ["email", "outlook chop"],
  },
};
