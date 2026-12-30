// Credential shapes for Microsoft 365 Copilot sign-in.
//
// The web sign-in produces a refresh token plus three identity fields the
// ChatHub URL and UploadFile headers need: the account email, the substrate
// object id, and the substrate tenant id (84df9e7f-… for consumer accounts).
// The refresh token is rotated by every token exchange, so it is stored in the
// auth entry's `key` as one JSON bundle and rewritten on each rotation.

export const DEFAULT_SUBSTRATE_TENANT = "84df9e7f-e9f6-40af-b435-aaaaaaaaaaaa"

export class CopilotError extends Error {
  constructor(message, { status = 502, code, signIn } = {}) {
    super(message)
    this.name = "CopilotError"
    this.status = status
    this.code = code
    this.signIn = signIn
  }
}

export const clean = (v) => (typeof v === "string" ? v.trim() : "")

// parseBundle accepts a JSON bundle string, an object, or a bare refresh
// token string. A M365-Copilot2API account export uses camelCase token keys
// and oid/tid and carries the currently cached access token and its expiry.
export function parseBundle(input) {
  let obj = input
  if (typeof input === "string") {
    const s = input.trim()
    if (!s) return {}
    if (s.startsWith("{")) {
      try {
        obj = JSON.parse(s)
      } catch {
        return {}
      }
    } else {
      obj = { refresh_token: s }
    }
  }
  if (!obj || typeof obj !== "object") return {}
  const gatewayAccount = [obj.refreshToken, obj.clientId, obj.oid, obj.tid].every((field) => clean(field))
  const accountType = clean(obj.account_type ?? obj.accountType) || (gatewayAccount ? "organization" : "")
  const clientId = clean(obj.client_id ?? obj.clientId)
  const accessToken = clean(obj.access_token ?? obj.accessToken)
  const expiresAt = obj.expires_at ?? obj.expiresAt
  return {
    refresh_token: clean(obj.refresh_token ?? obj.refreshToken ?? obj.refresh),
    email: clean(obj.email ?? obj.user ?? obj.account),
    object_id: clean(obj.object_id ?? obj.objectId ?? obj.oid),
    tenant_id: clean(obj.tenant_id ?? obj.tenantId ?? obj.substrate_tenant_id ?? obj.substrateTenantId ?? obj.tenant ?? obj.tid),
    ...(accountType ? { account_type: accountType } : {}),
    ...(clientId ? { client_id: clientId } : {}),
    ...(accessToken ? { access_token: accessToken, expires_at: expiresAt } : {}),
  }
}

export function bundleOf(creds) {
  return {
    refresh_token: creds.refresh_token,
    email: creds.email,
    object_id: creds.oid,
    tenant_id: creds.tenant,
    ...(creds.accountType ? { account_type: creds.accountType } : {}),
    ...(creds.clientId ? { client_id: creds.clientId } : {}),
  }
}

export function bundleKey(creds) {
  return JSON.stringify(bundleOf(creds))
}

// credsOf reads the stored magpie auth entry. The key may be a JSON bundle or
// a bare refresh token whose identity fields live in auth.metadata.
export function credsOf(auth) {
  if (!auth || typeof auth !== "object") return null
  const bundle = parseBundle(auth.key ?? auth.bundle ?? auth)
  const meta = auth.metadata && typeof auth.metadata === "object" ? auth.metadata : {}
  // An OAuth record's own refresh field is the one magpie renews and saves;
  // a legacy bundle left in key can hold an already-spent token.
  const refresh_token = clean(auth.refresh) || clean(bundle.refresh_token)
  const email = clean(bundle.email || meta.email || auth.email)
  const oid = clean(bundle.object_id || meta.oid || meta.objectId || meta.object_id || auth.accountId)
  const accountType = clean(bundle.account_type)
  const clientId = clean(bundle.client_id)
  const tenant = clean(bundle.tenant_id || meta.tenant || meta.tenantId || meta.tenant_id) ||
    (accountType === "organization" ? "" : DEFAULT_SUBSTRATE_TENANT)
  if (!refresh_token || !email || !oid) return null
  return {
    refresh_token, email, oid, tenant,
    ...(accountType ? { accountType } : {}),
    ...(clientId ? { clientId } : {}),
    ...(bundle.access_token ? { accessToken: bundle.access_token, expiresAt: Date.parse(bundle.expires_at) } : {}),
  }
}

export function bundleObject(creds) {
  return bundleOf(creds)
}
