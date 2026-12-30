// Microsoft 365 Copilot over HTTP and SignalR.
//
// Personal sign-in uses the consumer broker request. Organization sign-in
// exchanges the existing grant at the organization's Microsoft Entra tenant.
//
// Chat is the substrate SignalR hub:
//   wss://substrate.office.com/m365Copilot/Chathub/<objectId>@<tenant>?…
// handshake {"protocol":"json","version":1} then a stream invocation
// {type:4,target:"chat",arguments:[request]}. The answer arrives as `update`
// invocations (full messages and writeAtCursor deltas) plus a final stream item.
//
// Images are uploaded first:
//   POST https://substrate.office.com/m365Copilot/UploadFile  (multipart)
// which returns a docId. The chat message then carries message.imageUrl =
// docId and one messageAnnotations entry per uploaded image.

import { randomBytes, randomUUID } from "node:crypto"
import { CopilotError, DEFAULT_SUBSTRATE_TENANT, clean } from "./creds.mjs"

export const CLIENT_ID = "4765445b-32c6-49b0-83e6-1d93765276ca"
export const MSA_TENANT_ID = "9188040d-6c67-4c5b-b112-36a304b66dad"
export const ORIGIN = "https://copilot.com"
export const BROKER_REDIRECT = "https://copilot.com/spalanding"
export const TOKEN_URL = `https://login.microsoftonline.com/${MSA_TENANT_ID}/oauth2/v2.0/token`
export const SYDNEY_SCOPE = "https://substrate.office.com/sydney/v2/.default openid profile offline_access"
export const SUBSTRATE_ORIGIN = "https://substrate.office.com"
export const UPLOAD_URL = `${SUBSTRATE_ORIGIN}/m365Copilot/UploadFile`
export const USAGE_URL = `${SUBSTRATE_ORIGIN}/m365Copilot/UsageStatus?scenario=OfficeWebFreeConsumerCopilot&product=Office`
export const SCENARIO = "OfficeWebFreeConsumerCopilot"
export const SOURCE = "officeweb"
export const TOKEN_REFRESH_LEAD_MS = 120_000
const ORGANIZATION_ORIGIN = "https://copilot.cloud.microsoft"
const ORGANIZATION_SCENARIO = "OfficeWebIncludedCopilot"
const ORGANIZATION_SCOPE = "openid profile offline_access https://substrate.office.com/sydney/.default"
const GATEWAY_DEVICE_CLIENT_ID = "d3590ed6-52b3-4102-aeff-aad2292ab01c"
const UUID_PATTERN = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i
export const USER_AGENT =
  "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36"

const RECORD_SEPARATOR = "\x1e"

// The option-set list the copilot.com client sends by default. A chat request
// without the image/multi-image flags is answered normally but rejects image
// annotations; this is the set captured from the web client's config module.
export const DEFAULT_OPTIONS_SETS = [
  "add_custom_instructions",
  "agent_recommendations",
  "async_client_interaction",
  "at_mention_plugins_enable",
  "bizchat_enable_federated_connectors",
  "code_interpreter_interactive_charts",
  "code_interpreter_matplotlib_patching",
  "cwc_code_interpreter_citation_fix",
  "cwc_code_interpreter_interactive_charts_inline_image",
  "deepleo_networking_timeout_10minutes_canmore",
  "disable_cea_message_listener",
  "enable_batch_token_processing",
  "enable_confirmation_interstitial",
  "enable_deep_citations_lines",
  "enable_gg_gpt",
  "enable_inferred_memory_read",
  "enable_plugin_auth_interstitial",
  "enable_request_response_interstitials",
  "enable_response_action_processing",
  "enable_search_result_progress_messages",
  "enable_selective_url_redaction",
  "enterprise_code_interpreter_citation_fix",
  "enterprise_flux_image",
  "enterprise_flux_web",
  "enterprise_flux_work_code_interpreter",
  "enterprise_flux_work",
  "enterprise_pagination_support",
  "enterprise_table_context",
  "enterprise_toolbox_with_skdsstore",
  "flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch",
  "flux_v3_image_gen_enable_designer_dimensions_meta_prompting_in_system_prompts",
  "flux_v3_image_gen_enable_dimensions",
  "flux_v3_image_gen_enable_icon_dimensions",
  "flux_v3_image_gen_enable_non_watermarked_storage",
  "flux_v3_image_gen_enable_story",
  "flux_v3_image_gen_enable_system_text_with_params",
  "flux_v3_references",
  "gptvnorm2048",
  "pages_citations_multiturn",
  "rich_responses",
  "search_result_progress_messages_with_search_queries",
  "update_memory_plugin",
  "update_textdoc_response_after_streaming",
]

export const ALLOWED_MESSAGE_TYPES = [
  "Chat",
  "Suggestion",
  "InternalSearchQuery",
  "InternalSearchResult",
  "Disengaged",
  "InternalLoaderMessage",
  "Progress",
  "GeneratedCode",
  "RenderCardRequest",
  "AdsQuery",
  "SemanticSerp",
  "GenerateContentQuery",
  "GenerateGraphicArt",
  "SearchQuery",
  "ConfirmationCard",
  "AuthError",
  "DeveloperLogs",
  "TriggerPlugin",
  "HintInvocation",
  "MemoryUpdate",
  "EndOfRequest",
  "Internal",
  "TriggerConfirmation",
  "ResumeInvokeAction",
  "ResumeUserInputRequest",
  "TriggerUserInputRequest",
  "EscapeHatch",
  "TriggerPluginAuth",
  "ResumePluginAuth",
  "SwitchRespondingEndpoint",
  "NextTurnSuggestions",
  "ChatRequestReceived",
  "ChatName",
  "BillingInfo",
]

const ENTITY_ANNOTATION_TYPES = [
  "People",
  "Place",
  "Event",
  "Organization",
  "Topic",
  "PhoneNumber",
  "URL",
  "Email",
  "Date",
  "Time",
  "Money",
  "Quantity",
]

// ---- token exchange ------------------------------------------------------

export function tokenUrl() {
  const url = new URL(TOKEN_URL)
  url.searchParams.set("brk_client_id", CLIENT_ID)
  url.searchParams.set("brk_redirect_uri", BROKER_REDIRECT)
  return url
}

function organizationTenant(creds) {
  if (creds?.accountType !== "organization") return ""
  const tenant = clean(creds.tenant).toLowerCase()
  if (
    ![tenant, creds.oid, creds.clientId].every((id) => UUID_PATTERN.test(id)) ||
    tenant === MSA_TENANT_ID || tenant === DEFAULT_SUBSTRATE_TENANT
  ) {
    throw new CopilotError("Organization sign-in requires an organization tenant_id, object_id and client_id", {
      status: 400,
      code: "invalid_organization_credentials",
    })
  }
  return tenant
}

function organizationTokenExpiry(accessToken, fallback) {
  const parts = accessToken.split(".")
  if (parts.length !== 3) return fallback
  try {
    const payload = JSON.parse(Buffer.from(parts[1], "base64url").toString("utf8"))
    const jwtExpiry = Number(payload.exp) * 1000
    if (Number.isFinite(jwtExpiry) && jwtExpiry > 0 && Math.abs(jwtExpiry - fallback) > 60_000) return jwtExpiry
  } catch {
    // Some Microsoft access tokens are opaque to the client.
  }
  return fallback
}

export async function signInTokens(creds, { fetchImpl = globalThis.fetch } = {}) {
  if (creds.accountType === "organization" && creds.accessToken && creds.expiresAt > Date.now() + TOKEN_REFRESH_LEAD_MS) {
    organizationTenant(creds)
    return { accessToken: creds.accessToken, refreshToken: creds.refresh_token, expiresAt: creds.expiresAt }
  }
  return exchangeRefreshToken(creds.refresh_token, { creds, fetchImpl })
}

export async function exchangeRefreshToken(refreshToken, { creds, fetchImpl = globalThis.fetch } = {}) {
  const tenant = organizationTenant(creds)
  const organization = Boolean(tenant)
  const body = new URLSearchParams({
    client_id: organization ? creds.clientId : CLIENT_ID,
    grant_type: "refresh_token",
    refresh_token: refreshToken,
    scope: organization ? ORGANIZATION_SCOPE : SYDNEY_SCOPE,
  })
  if (!organization) body.set("client_info", "1")
  // Match the gateway's default authorities for its browser and device flows.
  const authority = organization && creds.clientId.toLowerCase() === GATEWAY_DEVICE_CLIENT_ID ? "common" : tenant
  const url = organization ? new URL(`https://login.microsoftonline.com/${authority}/oauth2/v2.0/token`) : tokenUrl()
  const res = await fetchImpl(url, {
    method: "POST",
    headers: {
      "content-type": "application/x-www-form-urlencoded",
      ...(organization
        ? { "x-anchormailbox": `Oid:${creds.oid}@${tenant}` }
        : { origin: ORIGIN, referer: `${ORIGIN}/`, "user-agent": USER_AGENT }),
    },
    redirect: "error",
    body,
  })
  const text = await res.text()
  let json
  try {
    json = JSON.parse(text)
  } catch {
    json = {}
  }
  if (!res.ok || !json.access_token) {
    const desc = String(json.error_description || json.error || text || "no response").slice(0, 260)
    const expired =
      /invalid_grant|AADSTS70000|AADSTS70008|AADSTS9002313|AADSTS700082|interaction_required|consent_required/i.test(desc) ||
      (res.status === 400 && !/invalid_request|AADSTS90002/i.test(desc))
    throw new CopilotError(`Microsoft token refresh failed (HTTP ${res.status}): ${desc}`, {
      status: expired ? 401 : 502,
      code: "token_refresh",
      signIn: expired ? "expired" : undefined,
    })
  }
  const expiresAt = Date.now() + (Number(json.expires_in) || 3600) * 1000
  return {
    accessToken: json.access_token,
    refreshToken: clean(json.refresh_token) || refreshToken,
    expiresAt: organization ? organizationTokenExpiry(json.access_token, expiresAt) : expiresAt,
  }
}

// ---- image upload --------------------------------------------------------

function fileExtOf(fileName, mime) {
  const fromName = clean(fileName).split(".").pop()?.toLowerCase()
  if (fromName && /^[a-z0-9]{2,5}$/.test(fromName) && fromName !== clean(fileName).toLowerCase()) return fromName
  const fromMime = clean(mime).split("/")[1]?.split("+")[0]?.toLowerCase()
  if (fromMime === "jpeg") return "jpg"
  if (fromMime && /^[a-z0-9]{2,5}$/.test(fromMime)) return fromMime
  return "png"
}

export async function uploadImage(
  { creds, token, dataUrl, fileName, conversationId },
  { fetchImpl = globalThis.fetch } = {},
) {
  const name = clean(fileName) || "image.png"
  const organization = creds.accountType === "organization"
  const form = organization ? new URLSearchParams() : new FormData()
  form.append("scenario", "UploadImage")
  form.append("conversationId", conversationId)
  form.append("FileBase64", dataUrl)
  form.append("optionsSets", "cwcgptvsan")
  if (organization) {
    form.append("optionsSets", "flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch")
  } else {
    form.append("FileName", name)
  }
  const res = await fetchImpl(UPLOAD_URL, {
    method: "POST",
    headers: {
      authorization: `Bearer ${token}`,
      ...(organization
        ? { origin: ORGANIZATION_ORIGIN, referer: `${ORGANIZATION_ORIGIN}/`, "x-scenario": ORGANIZATION_SCENARIO }
        : { origin: ORIGIN, "x-scenario": SCENARIO, "x-anchormailbox": `MSA:${creds.email}` }),
      "x-variants": "feature.EnableImageSupportInUploadFile",
      "user-agent": USER_AGENT,
    },
    body: form,
  })
  if (res.status === 417) {
    throw new CopilotError("Copilot rejected the image (content filter, HTTP 417)", { status: 400, code: "image_rai" })
  }
  if (res.status === 401 || res.status === 403) {
    throw new CopilotError(`UploadFile refused the sign-in (HTTP ${res.status})`, { status: 401, code: "upload_auth" })
  }
  if (!res.ok) {
    const text = (await res.text().catch(() => "")).slice(0, 240)
    throw new CopilotError(`UploadFile answered HTTP ${res.status}: ${text}`, { status: res.status === 429 ? 429 : 502, code: "upload_failed" })
  }
  let json
  try {
    json = await res.json()
  } catch {
    throw new CopilotError("UploadFile returned no JSON", { status: 502, code: "upload_failed" })
  }
  if (!json?.docId || (json.result?.value && json.result.value !== "Success")) {
    throw new CopilotError(`UploadFile was not accepted: ${JSON.stringify(json).slice(0, 240)}`, { status: 502, code: "upload_failed" })
  }
  const fileType = clean(json.fileType).replace(/^\./, "") || fileExtOf(name, "")
  return { docId: json.docId, fileName: clean(json.fileName) || name, fileType }
}

// ---- chat request / URL --------------------------------------------------

export function buildChatUrl({ creds, token, conversationId, requestId, clientSessionId }) {
  const hex = randomBytes(16).toString("hex")
  const sessionId = hex.replace(/^(.{8})(.{4})(.{4})(.{4})(.{12})$/, "$1-$2-$3-$4-$5")
  const organization = creds.accountType === "organization"
  const chatRequestId = organization ? (requestId || sessionId) : hex
  const q = new URLSearchParams({
    scenario: organization ? ORGANIZATION_SCENARIO : SCENARIO,
    source: organization ? JSON.stringify(SOURCE) : SOURCE,
    product: "Office",
    agentHost: "Bizchat.FullScreen",
    licenseType: organization ? "Starter" : "Free",
    isEdu: "false",
    agent: "web",
    chatsessionid: chatRequestId,
    XRoutingParameterSessionKey: organization ? chatRequestId : creds.oid,
    clientrequestid: chatRequestId,
    "X-SessionId": organization ? (clientSessionId || sessionId) : sessionId,
    ConversationId: conversationId,
    access_token: token,
  })
  return `wss://substrate.office.com/m365Copilot/Chathub/${creds.oid}@${creds.tenant}?${q.toString()}`
}

export function buildChatRequest({
  conversationId,
  text,
  images = [],
  requestId = randomUUID(),
  clientSessionId = randomUUID(),
  isStartOfSession = true,
  optionsSets = DEFAULT_OPTIONS_SETS,
  tone,
  accountType,
}) {
  const organization = accountType === "organization"
  const tz = Intl.DateTimeFormat().resolvedOptions().timeZone
  const clientInfo = {
    clientPlatform: organization ? "mcmcopilot-web" : "web",
    clientAppName: "Office",
    clientSessionId,
    clientAppType: "Web",
    ...(organization ? { clientEntrypoint: "mcmcopilot-officeweb", productEntryPoint: "ChatPanel" } : {}),
  }
  const message = {
    author: "user",
    inputMethod: "Keyboard",
    text,
    entityAnnotationTypes: ENTITY_ANNOTATION_TYPES,
    requestId,
    locationInfo: { timeZoneOffset: -new Date().getTimezoneOffset() / 60, ...(tz ? { timeZone: tz } : {}) },
    locale: "en-us",
    messageType: "Chat",
    adaptiveCards: [],
    experienceType: organization ? "Default" : 0,
    ...(organization ? { clientInfo } : {}),
  }
  if (images.length) {
    if (!organization) message.imageUrl = images[0].docId
    message.messageAnnotations = images.map((img) => ({
      id: img.docId,
      text: img.fileName,
      messageAnnotationType: "ImageFile",
      messageAnnotationMetadata: {
        "@type": "File",
        annotationType: "File",
        fileType: img.fileType,
        fileName: img.fileName,
      },
    }))
  }
  return {
    requestId,
    traceId: requestId,
    conversationId,
    source: SOURCE,
    optionsSets,
    streamingMode: "ConciseWithPadding",
    allowedMessageTypes: ALLOWED_MESSAGE_TYPES,
    sliceIds: [],
    threadLevelGptId: {},
    options: {},
    extraExtensionParameters: {},
    isStartOfSession: organization ? false : isStartOfSession,
    locale: "en-us",
    clientInfo,
    ...(organization ? { sessionId: clientSessionId, clientCorrelationId: requestId } : {}),
    ...(tone ? { tone } : {}),
    message,
    gptDefinitions: [],
  }
}

// ---- chat streaming parser -----------------------------------------------

const SKIP_MESSAGE_TYPES = new Set([
  "Progress",
  "InternalLoaderMessage",
  "ChatName",
  "Internal",
  "HintInvocation",
  "Suggestion",
  "InternalSearchQuery",
  "InternalSearchResult",
  "NextTurnSuggestions",
  "PromotedCapabilities",
  "ChatRequestReceived",
  "BillingInfo",
  "MeteringInfo",
  "MeteringOutOfCredits",
  "AdsQuery",
  "SemanticSerp",
  "SearchQuery",
  "ConfirmationCard",
  "AuthError",
  "DeveloperLogs",
  "EndOfRequest",
])

export function isAnswerMessage(m) {
  if (!m || typeof m !== "object") return false
  if (m.author !== "bot") return false
  if (typeof m.text !== "string" || m.text.length === 0) return false
  if (SKIP_MESSAGE_TYPES.has(m.messageType || "")) return false
  if (m.contentType === "EarlyProgress") return false
  return true
}

// createAnswerAccumulator turns the `update` frames and the final stream item
// into one answer string. Text arrives first as an answer message chunk, then
// as writeAtCursor deltas, then as a full message update with the final text.
export function createAnswerAccumulator(onDelta = () => {}) {
  let emitted = ""
  let finalText = ""
  let origin = ""
  const emit = (delta) => {
    if (!delta) return
    emitted += delta
    onDelta(delta)
  }
  return {
    get text() {
      return finalText || emitted
    },
    onUpdate(args) {
      if (!args || typeof args !== "object") return
      const messages = Array.isArray(args.messages) ? args.messages : []
      for (const m of messages) {
        if (!isAnswerMessage(m)) continue
        if (m.contentOrigin) origin = String(m.contentOrigin)
        const text = m.text
        if (text === emitted) continue
        if (text.startsWith(emitted)) emit(text.slice(emitted.length))
        else if (!emitted) emit(text)
      }
      if (typeof args.writeAtCursor === "string" && args.writeAtCursor.length > 0) emit(args.writeAtCursor)
    },
    finish(item) {
      const messages = Array.isArray(item?.messages) ? item.messages : []
      let answer = ""
      for (const m of messages) {
        if (!isAnswerMessage(m)) continue
        answer = m.text
        if (m.contentOrigin) origin = String(m.contentOrigin)
      }
      if (answer) finalText = answer
      if (finalText && finalText !== emitted) {
        if (!emitted) emit(finalText)
        else if (finalText.startsWith(emitted)) emit(finalText.slice(emitted.length))
        else if (finalText.length > emitted.length) emit(finalText.slice(emitted.length))
      }
      return { text: finalText || emitted, contentOrigin: origin }
    },
  }
}

const RESULT_STATUS = {
  InvalidRequest: 400,
  InvalidSession: 401,
  UnauthorizedRequest: 403,
  OutOfCredits: 429,
  MeteringOutOfCredits: 429,
  Throttled: 429,
  PerUserThrottled: 429,
  PerHourThrottled: 429,
  PerResourceThrottled: 429,
  ThrottledByLLM: 429,
  AsyncChannelTimeout: 504,
  Canceled: 499,
  InternalError: 502,
  NoResponseReturned: 502,
  NoResultReturned: 502,
  UnexpectedError: 502,
}

export function resultError(result) {
  if (!result || result.value === "Success") return null
  const value = String(result.value || "Unknown")
  const errorCode = result.errorCode ? String(result.errorCode) : ""
  const challenge = errorCode === "ChallengeProofRequired" || errorCode === "ChallengeProofRejected"
  const detail = challenge
    ? "Conversation requires a browser verification challenge (Turnstile)"
    : clean(result.message) || value
  const status = challenge ? 403 : RESULT_STATUS[value] ?? 502
  return new CopilotError(
    `Copilot returned ${value}${errorCode ? ` (${errorCode})` : ""}: ${detail.slice(0, 240)}`,
    { status, code: errorCode || value, signIn: value === "InvalidSession" ? "expired" : undefined },
  )
}

// ---- WebSocket chat ------------------------------------------------------

export async function runChat({
  creds,
  token,
  conversationId,
  text,
  images = [],
  requestId = randomUUID(),
  isStartOfSession = true,
  optionsSets,
  tone,
  signal,
  onDelta,
  WebSocketImpl = globalThis.WebSocket,
  timeouts = {},
}) {
  const request = buildChatRequest({ conversationId, text, images, requestId, isStartOfSession, optionsSets, tone, accountType: creds.accountType })
  return await runChatRequest({ creds, token, request, signal, onDelta, WebSocketImpl, timeouts })
}

export async function runChatRequest({
  creds,
  token,
  request,
  signal,
  onDelta,
  WebSocketImpl = globalThis.WebSocket,
  timeouts = {},
}) {
  if (typeof WebSocketImpl !== "function") {
    throw new CopilotError("This runtime has no WebSocket client", { status: 500, code: "no_websocket" })
  }
  const openTimeoutMs = timeouts.open ?? 15_000
  // The upstream request asks for its ten-minute network timeout. A long
  // Magic/Reasoning turn streams progress for minutes, so the shorter timer
  // measures silence between frames, and the outer timer caps the turn.
  const idleTimeoutMs = timeouts.idle ?? timeouts.turn ?? 180_000
  const maxTurnMs = timeouts.max ?? Math.max(600_000, idleTimeoutMs)
  const url = buildChatUrl({
    creds,
    token,
    conversationId: request.conversationId,
    requestId: request.requestId,
    clientSessionId: request.clientInfo?.clientSessionId,
  })
  const invocationId = randomUUID()
  const acc = createAnswerAccumulator(onDelta)

  return await new Promise((resolve, reject) => {
    let settled = false
    let opened = false
    let handshake = false
    let sentInvocation = false
    let item = null
    let ws
    let openTimer
    let idleTimer
    let turnTimer

    const cleanup = () => {
      clearTimeout(openTimer)
      clearTimeout(idleTimer)
      clearTimeout(turnTimer)
      signal?.removeEventListener?.("abort", onAbort)
      try {
        ws?.close()
      } catch {
        /* already closed */
      }
    }
    const fail = (error) => {
      if (settled) return
      settled = true
      cleanup()
      reject(error)
    }
    const succeed = (value) => {
      if (settled) return
      settled = true
      cleanup()
      resolve(value)
    }
    const onAbort = () => {
      try {
        ws?.send(
          JSON.stringify({ type: 4, invocationId: randomUUID(), target: "stop", arguments: [{ StopReason: "ClientRequested" }] }) +
            RECORD_SEPARATOR,
        )
      } catch {
        /* socket already closing */
      }
      fail(new CopilotError("Copilot request was aborted", { status: 499, code: "aborted" }))
    }
    if (signal?.aborted) return onAbort()
    signal?.addEventListener?.("abort", onAbort, { once: true })

    try {
      ws = creds.accountType === "organization"
        ? new WebSocketImpl(url, { headers: { origin: ORGANIZATION_ORIGIN, "user-agent": USER_AGENT } })
        : new WebSocketImpl(url)
    } catch (error) {
      return fail(new CopilotError(`Could not open Copilot WebSocket: ${error?.message ?? error}`, { status: 502, code: "ws_open" }))
    }

    openTimer = setTimeout(() => {
      fail(new CopilotError("Copilot WebSocket did not connect in time", { status: 504, code: "ws_open_timeout" }))
    }, openTimeoutMs)

    const turnTimedOut = () =>
      fail(new CopilotError("Copilot did not finish the turn in time", { status: 504, code: "turn_timeout" }))
    const armIdle = () => {
      clearTimeout(idleTimer)
      idleTimer = setTimeout(turnTimedOut, idleTimeoutMs)
    }

    ws.onopen = () => {
      opened = true
      openTimer && clearTimeout(openTimer)
      openTimer = undefined
      ws.send(JSON.stringify({ protocol: "json", version: 1 }) + RECORD_SEPARATOR)
      armIdle()
      turnTimer = setTimeout(turnTimedOut, maxTurnMs)
    }

    ws.onerror = (event) => {
      if (!opened) {
        fail(new CopilotError("Copilot WebSocket connection failed", { status: 502, code: "ws_open" }))
      }
    }

    ws.onclose = (event) => {
      if (settled) return
      const code = !opened ? "ws_open" : sentInvocation ? "ws_closed" : "ws_handshake"
      fail(
        new CopilotError(`Copilot WebSocket closed before the turn finished (code ${event?.code ?? "?"})`, {
          status: 502,
          code,
        }),
      )
    }

    ws.onmessage = (event) => {
      const raw = typeof event?.data === "string" ? event.data : String(event?.data ?? "")
      for (const frame of raw.split(RECORD_SEPARATOR)) {
        if (!frame) continue
        let msg
        try {
          msg = JSON.parse(frame)
        } catch {
          continue
        }
        // A SignalR ping keeps the socket warm, not the turn moving.
        if (msg.type !== 6) armIdle()
        if (!handshake) {
          if (msg.type === undefined && Object.keys(msg).length === 0) {
            handshake = true
            sentInvocation = true
            ws.send(
              JSON.stringify({ type: 4, invocationId, target: "chat", arguments: [request] }) + RECORD_SEPARATOR,
            )
          }
          continue
        }
        if (msg.type === 6) continue // SignalR ping
        if (msg.type === 1 && msg.target === "update") {
          acc.onUpdate(msg.arguments?.[0])
          continue
        }
        if (msg.type === 2 && msg.invocationId === invocationId) {
          item = msg.item ?? {}
          continue
        }
        if (msg.type === 3 && msg.invocationId === invocationId) {
          if (msg.error) {
            const text = typeof msg.error === "string" ? msg.error : JSON.stringify(msg.error)
            return fail(new CopilotError(`Copilot invocation failed: ${String(text).slice(0, 240)}`, { status: 502, code: "invocation" }))
          }
          const result = item?.result
          const error = resultError(result)
          if (error) return fail(error)
          if (!item) return fail(new CopilotError("Copilot returned no response item", { status: 502, code: "no_item" }))
          const { text, contentOrigin } = acc.finish(item)
          if (!text) return fail(new CopilotError("Copilot returned an empty answer", { status: 502, code: "empty_answer" }))
          const metering = Array.isArray(result?.meteringInformation) ? result.meteringInformation : []
          return succeed({
            text,
            metering,
            contentOrigin,
            requestId: request.requestId,
            conversationId: request.conversationId,
          })
        }
      }
    }
  })
}

// ---- usage ---------------------------------------------------------------

export async function fetchUsage({ token, fetchImpl = globalThis.fetch } = {}) {
  const res = await fetchImpl(USAGE_URL, {
    headers: { authorization: `Bearer ${token}`, origin: ORIGIN, "user-agent": USER_AGENT },
  })
  if (res.status === 401 || res.status === 403) {
    throw new CopilotError(`UsageStatus refused the sign-in (HTTP ${res.status})`, { status: 401, code: "usage_auth", signIn: "expired" })
  }
  if (!res.ok) throw new CopilotError(`UsageStatus answered HTTP ${res.status}`, { status: res.status, code: "usage_failed" })
  const json = await res.json()
  const raw = json?.meteringInformation
  return Array.isArray(raw) ? raw : Array.isArray(raw?.$values) ? raw.$values : []
}

export function usageWindows(metering, { accountId } = {}) {
  const list = Array.isArray(metering) ? metering : []
  const windows = []
  const cost = list.find((m) => m?.meteredResource === "CostQuota")
  if (cost && Number.isFinite(Number(cost.limit ?? cost.totalAllowance))) {
    const limit = Number(cost.limit ?? cost.totalAllowance)
    const remaining = Number(cost.remainingAllowance ?? 0)
    const amount = Math.max(0, limit - remaining)
    windows.push({
      name: "Copilot credits (daily)",
      amount,
      limit,
      unit: "credits",
      display: `${remaining}/${limit} left`,
      resetAt: cost.resetAt,
    })
  }
  const turns = list.find((m) => m?.meteredResource === "TotalTurnUsage")
  if (turns && Number.isFinite(Number(turns.totalAllowance))) {
    const limit = Number(turns.totalAllowance)
    const remaining = Number(turns.remainingAllowance ?? 0)
    windows.push({
      name: "Daily turns",
      amount: Math.max(0, limit - remaining),
      limit,
      unit: "turns",
      display: `${remaining}/${limit} left`,
      resetAt: turns.resetAt,
    })
  }
  return { plan: "Microsoft 365 Copilot (Free)", windows, ...(accountId ? { accountId } : {}) }
}
