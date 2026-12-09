import { createNestablePublicClientApplication, InteractionRequiredAuthError } from "@azure/msal-browser";

const GRAPH = "https://graph.microsoft.com/v1.0";
export const SCOPES = ["User.Read", "Mail.Send", "Mail.ReadWrite", "Contacts.Read"];

let msal = null;
let msalKey = "";
let account = null;

export function naaSupported() {
  try {
    return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
  } catch {
    return false;
  }
}

async function getMsal({ clientId, tenant }) {
  if (!clientId) throw new Error("Bitte zuerst in den Einstellungen (⚙) die Anwendungs-ID eintragen.");
  const key = clientId + "|" + (tenant || "common");
  if (!msal || msalKey !== key) {
    msal = await createNestablePublicClientApplication({
      auth: { clientId, authority: "https://login.microsoftonline.com/" + (tenant || "common") },
      cache: { cacheLocation: "localStorage" },
    });
    msalKey = key;
    account = null;
  }
  return msal;
}

export async function getToken(cfg) {
  if (typeof window !== "undefined" && window.__SP_TEST_TOKEN__) return window.__SP_TEST_TOKEN__; // automated tests only
  if (!naaSupported()) {
    throw new Error(
      "Diese Outlook-Version unterstützt die Anmeldung für Add-ins noch nicht. Bitte Outlook aktualisieren oder Outlook im Web bzw. das neue Outlook verwenden."
    );
  }
  const app = await getMsal(cfg);
  const req = { scopes: SCOPES };
  if (account) req.account = account;
  try {
    const r = await app.acquireTokenSilent(req);
    account = r.account;
    return r.accessToken;
  } catch (e) {
    if (!(e instanceof InteractionRequiredAuthError) && account) throw e;
    const r = await app.acquireTokenPopup({ scopes: SCOPES });
    account = r.account;
    return r.accessToken;
  }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

export async function graph(cfg, method, path, body, { raw = false, headers = {} } = {}) {
  for (let attempt = 0; ; attempt++) {
    const token = await getToken(cfg);
    const res = await fetch(path.startsWith("http") ? path : GRAPH + path, {
      method,
      headers: { Authorization: "Bearer " + token, ...(body && !raw ? { "Content-Type": "application/json" } : {}), ...headers },
      body: body ? (raw ? body : JSON.stringify(body)) : undefined,
    });
    if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 6) {
      const wait = Number(res.headers.get("Retry-After")) || 2 ** attempt * 2;
      await sleep(wait * 1000);
      continue;
    }
    if (!res.ok) {
      let msg = res.status + " " + res.statusText;
      try {
        const j = await res.json();
        if (j.error?.message) msg = j.error.message + " (" + (j.error.code || res.status) + ")";
      } catch {}
      throw new Error(msg);
    }
    if (res.status === 202 || res.status === 204) return null;
    const type = res.headers.get("Content-Type") || "";
    return type.includes("json") ? res.json() : res.text();
  }
}

export async function me(cfg) {
  return graph(cfg, "GET", "/me?$select=displayName,mail,userPrincipalName");
}

export async function listContacts(cfg) {
  const out = [];
  let url =
    "/me/contacts?$top=500&$select=title,givenName,surname,displayName,emailAddresses,companyName,jobTitle,department,businessPhones,homePhones,mobilePhone,businessAddress,homeAddress,categories";
  while (url) {
    const r = await graph(cfg, "GET", url);
    out.push(...(r.value || []));
    url = r["@odata.nextLink"] || null;
  }
  return out;
}

// --- sending -------------------------------------------------------------

const INLINE_LIMIT = 3 * 1024 * 1024; // keep sendMail request under Graph's 4 MB limit
const CHUNK = 320 * 1024 * 10; // upload session chunk (multiple of 320 KiB)

// att: {name, contentType, bytes: Uint8Array, base64?: string, isInline?, contentId?}
function toB64(att) {
  if (att.base64) return att.base64;
  let s = "";
  const b = att.bytes;
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
  att.base64 = btoa(s);
  return att.base64;
}

function attJson(att) {
  return {
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: att.name,
    contentType: att.contentType || "application/octet-stream",
    contentBytes: toB64(att),
    ...(att.isInline ? { isInline: true, contentId: att.contentId } : {}),
  };
}

const size = (a) => (a.bytes ? a.bytes.length : Math.ceil((a.base64.length * 3) / 4));

/**
 * msg: {subject, body, html, to[], cc[], bcc[], replyTo[], from, importance, readReceipt, deliveryReceipt,
 *       attachments[], deferUntil (Date|null)}
 * opts: {mode: "send"|"draft", saveToSent}
 */
export async function sendMessage(cfg, msg, opts) {
  const recips = (list) => list.map((a) => ({ emailAddress: typeof a === "string" ? { address: a } : a }));
  const message = {
    subject: msg.subject,
    body: { contentType: msg.html ? "HTML" : "Text", content: msg.body },
    toRecipients: recips(msg.to),
    ccRecipients: recips(msg.cc || []),
    bccRecipients: recips(msg.bcc || []),
    importance: msg.importance || "normal",
    isReadReceiptRequested: !!msg.readReceipt,
    isDeliveryReceiptRequested: !!msg.deliveryReceipt,
  };
  if (msg.replyTo?.length) message.replyTo = recips(msg.replyTo);
  if (msg.from) message.from = { emailAddress: { address: msg.from } };
  if (msg.deferUntil && opts.mode === "send") {
    message.singleValueExtendedProperties = [{ id: "SystemTime 0x3FEF", value: msg.deferUntil.toISOString() }];
  }

  const atts = msg.attachments || [];
  const total = atts.reduce((s, a) => s + size(a), 0);

  if (opts.mode === "send" && total <= INLINE_LIMIT) {
    message.attachments = atts.map(attJson);
    await graph(cfg, "POST", "/me/sendMail", { message, saveToSentItems: opts.saveToSent !== false });
    return { status: msg.deferUntil ? "scheduled" : "sent" };
  }

  // Large attachments or draft mode: create draft, attach, then send (or leave as draft)
  const small = atts.filter((a) => size(a) <= INLINE_LIMIT);
  const large = atts.filter((a) => size(a) > INLINE_LIMIT);
  let budget = INLINE_LIMIT;
  message.attachments = [];
  const later = [];
  for (const a of small) {
    if (size(a) <= budget) { message.attachments.push(attJson(a)); budget -= size(a); }
    else later.push(a);
  }
  const draft = await graph(cfg, "POST", "/me/messages", message);
  for (const a of later) await graph(cfg, "POST", `/me/messages/${draft.id}/attachments`, attJson(a));
  for (const a of large) await uploadLarge(cfg, draft.id, a);
  if (opts.mode === "draft") return { status: "draft" };
  await graph(cfg, "POST", `/me/messages/${draft.id}/send`);
  return { status: msg.deferUntil ? "scheduled" : "sent" };
}

async function uploadLarge(cfg, messageId, att) {
  const bytes = att.bytes || Uint8Array.from(atob(att.base64), (c) => c.charCodeAt(0));
  const session = await graph(cfg, "POST", `/me/messages/${messageId}/attachments/createUploadSession`, {
    AttachmentItem: {
      attachmentType: "file",
      name: att.name,
      size: bytes.length,
      contentType: att.contentType || "application/octet-stream",
      ...(att.isInline ? { isInline: true, contentId: att.contentId } : {}),
    },
  });
  for (let start = 0; start < bytes.length; start += CHUNK) {
    const end = Math.min(start + CHUNK, bytes.length);
    // The upload URL is pre-authenticated; it must not get an Authorization header.
    const res = await fetch(session.uploadUrl, {
      method: "PUT",
      headers: { "Content-Range": `bytes ${start}-${end - 1}/${bytes.length}`, "Content-Type": "application/octet-stream" },
      body: bytes.subarray(start, end),
    });
    if (!res.ok) throw new Error(`Upload von ${att.name} fehlgeschlagen (${res.status})`);
  }
}
