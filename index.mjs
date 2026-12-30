// Microsoft 365 Copilot as a magpie provider plugin.
//
// Sign-in is a Microsoft refresh token bundle imported through the plugin's
// auth method. Chat runs over the substrate SignalR Chathub; image inputs are
// uploaded to /m365Copilot/UploadFile first and attached to the message as
// image annotations.
//
// The upstream keeps history per conversationId, but OpenAI clients send the
// whole message list on every call. Each request is therefore flattened into
// one prompt and sent in a fresh conversation, so system prompts, edits and
// concurrent requests all behave the OpenAI way.

import { randomUUID } from "node:crypto"
import {
  TOKEN_REFRESH_LEAD_MS,
  exchangeRefreshToken,
  fetchUsage,
  runChat,
  signInTokens,
  uploadImage,
  usageWindows,
} from "./src/api.mjs"
import { CopilotError, bundleKey, clean, credsOf } from "./src/creds.mjs"
import { flattenMessages, resolveImage } from "./src/prompt.mjs"
import { CHAT_BASE, DEFAULT_MODEL_ID, MODEL_TONES, NPM, modelRows } from "./src/models.mjs"
import { parseToolReply, resolveTools, toOpenAIToolCalls } from "./src/tools.mjs"

const ID = "m365-copilot"
const NAME = "Microsoft 365 Copilot"
const PASS_THROUGH = new Set([400, 401, 402, 403, 404, 429])

export function accountsOf(auths) {
  const list = Array.isArray(auths) ? auths : [auths]
  const out = []
  for (const auth of list) {
    const creds = credsOf(auth)
    if (creds) out.push({ auth, creds })
  }
  return out
}

export function createPlugin({
  client,
  fetchImpl = globalThis.fetch,
  WebSocketImpl = globalThis.WebSocket,
} = {}) {
  // magpie owns the OAuth sign-in: auth.refresh renews the token before it
  // is due, and the loader uses the access token that renewal saved.
  async function uploadAll({ creds, token, images, conversationId }) {
    const uploaded = []
    for (const image of images) {
      const resolved = await resolveImage(image, { fetchImpl })
      uploaded.push(
        await uploadImage(
          { creds, token, dataUrl: resolved.dataUrl, fileName: resolved.fileName, conversationId },
          { fetchImpl },
        ),
      )
    }
    return uploaded
  }

  async function executeTurn({ creds, token, images, text, tone, signal, onDelta }) {
    const conversationId = randomUUID()
    const uploaded = await uploadAll({ creds, token, images, conversationId })
    const prompt = text || (uploaded.length ? "Describe the image." : "")
    if (!prompt) throw new CopilotError("m365-copilot: empty prompt", { status: 400, code: "bad_request" })
    return await runChat({
      creds,
      token,
      conversationId,
      text: prompt,
      images: uploaded,
      tone,
      signal,
      onDelta,
      WebSocketImpl,
    })
  }

  return {
    async config(cfg) {
      cfg.provider ??= {}
      cfg.provider[ID] ??= { name: NAME, npm: NPM, api: CHAT_BASE, models: {} }
      cfg.provider[ID].models = {
        ...modelRows({ url: CHAT_BASE, npm: NPM }),
        ...(cfg.provider[ID].models || {}),
      }
    },

    provider: {
      id: ID,
      async models(provider, { auth } = {}) {
        // Three consumer routing modes (auto, quick, thinking); the catalog is static.
        void provider
        void auth
        return modelRows({ url: CHAT_BASE, npm: NPM })
      },
    },

    auth: {
      provider: ID,
      maxConcurrency: 1,
      // magpie renews the sign-in before its end, once per account, from
      // the background keep-alive and before requests, models and usage;
      // every exchange rotates the refresh token.
      refreshLead: TOKEN_REFRESH_LEAD_MS,
      rotating: true,
      async refresh(auth) {
        const creds = credsOf(auth)
        if (!creds) return undefined
        const fresh = await exchangeRefreshToken(creds.refresh_token, { creds, fetchImpl })
        const rotated = { ...creds, refresh_token: fresh.refreshToken }
        return {
          access: fresh.accessToken,
          refresh: fresh.refreshToken,
          expires: fresh.expiresAt,
          key: bundleKey(rotated),
          accountId: auth?.accountId || rotated.oid,
          metadata: {
            ...(auth?.metadata && typeof auth.metadata === "object" ? auth.metadata : {}),
            email: rotated.email,
            oid: rotated.oid,
            tenant: rotated.tenant,
          },
        }
      },
      methods: [
        {
          type: "api",
          label: "Import Microsoft 365 Copilot sign-in JSON",
          prompts: [
            {
              type: "text",
              key: "bundle",
              message: "Sign-in JSON (paste one M365-Copilot2API account export or a Copilot sign-in bundle)",
            },
          ],
          async authorize(inputs = {}) {
            const raw = typeof inputs === "string" ? inputs : inputs?.bundle ?? inputs?.key ?? inputs
            const meta = inputs && typeof inputs === "object" ? inputs : {}
            const creds = credsOf({ key: raw, metadata: meta })
            if (!creds) {
              return {
                type: "failed",
                error: "refresh_token, email, and object_id are required in the sign-in bundle",
              }
            }
            if (creds.accountType && !["personal", "organization"].includes(creds.accountType)) {
              return { type: "failed", error: "account_type must be personal or organization" }
            }
            try {
              const fresh = await signInTokens(creds, { fetchImpl })
              const rotated = { ...creds, refresh_token: fresh.refreshToken }
              if (creds.accountType !== "organization") {
                try {
                  await fetchUsage({ token: fresh.accessToken, fetchImpl })
                } catch (error) {
                  if (error?.status === 401) {
                    return { type: "failed", error: "Microsoft rejected this account's token. Sign in again." }
                  }
                }
              }
              return {
                type: "success",
                access: fresh.accessToken,
                refresh: rotated.refresh_token,
                expires: fresh.expiresAt,
                key: bundleKey(rotated),
                accountId: rotated.oid,
                metadata: { email: rotated.email, oid: rotated.oid, tenant: rotated.tenant },
              }
            } catch (error) {
              return { type: "failed", error: `Sign-in verification failed: ${error?.message ?? String(error)}` }
            }
          },
        },
      ],

      async loader(getAuth) {
        return {
          baseURL: CHAT_BASE,
          apiKey: "",
          async fetch(input, init) {
            const request = new Request(input, init)
            try {
              const url = new URL(request.url)
              if (request.method !== "POST" || !url.pathname.endsWith("/chat/completions")) {
                throw new CopilotError(`m365-copilot: ${request.method} ${url.pathname} is not served by this provider`, {
                  status: 404,
                  code: "not_found",
                })
              }
              const account = accountsOf(await getAuth())[0]
              const token = clean(account?.auth?.access)
              if (!account || account.auth?.type !== "oauth" || !token) {
                throw new CopilotError("m365-copilot: not signed in", {
                  status: 401,
                  code: "not_signed_in",
                  signIn: "expired",
                })
              }
              let body
              try {
                body = await request.json()
              } catch {
                throw new CopilotError("m365-copilot: request body is not JSON", { status: 400, code: "bad_request" })
              }
              const requested = clean(body?.model).replace(new RegExp(`^${ID}/`), "")
              const model = requested || DEFAULT_MODEL_ID
              if (!Object.prototype.hasOwnProperty.call(MODEL_TONES, model)) {
                throw new CopilotError(
                  `m365-copilot: model ${JSON.stringify(body?.model)} is not available (available: ${Object.keys(MODEL_TONES).join(", ")})`,
                  { status: 404, code: "unknown_model" },
                )
              }
              const tone = MODEL_TONES[model]
              const toolSetup = resolveTools(body?.tools, body?.tool_choice)
              const { text, images, promptChars } = flattenMessages(body?.messages, {
                toolInstruction: toolSetup.instruction,
                toolReminder: toolSetup.reminder,
              })
              const creds = { ...account.creds }
              const signal = request.signal
              if (body?.stream === true) {
                return streamResponse({
                  model,
                  promptChars,
                  run: (onDelta) =>
                    executeTurn({ creds, token, images, text, tone, signal, onDelta }),
                  parseReply: toolSetup.enabled
                    ? (answer) => parseToolReply(answer, toolSetup.names)
                    : null,
                })
              }
              const result = await executeTurn({ creds, token, images, text, tone, signal })
              const reply = toolSetup.enabled
                ? parseToolReply(result.text, toolSetup.names)
                : { calls: [], text: result.text }
              return Response.json(
                completionBody(model, reply.text, promptChars, {
                  toolCalls: reply.calls.length ? toOpenAIToolCalls(reply.calls) : null,
                }),
              )
            } catch (error) {
              return errorResponse(error)
            }
          },
        }
      },

      async usage(getAuth) {
        const account = accountsOf(await getAuth())[0]
        const token = clean(account?.auth?.access)
        if (!account || !token || account.creds.accountType === "organization") return { windows: [] }
        const creds = { ...account.creds }
        try {
          const metering = await fetchUsage({ token, fetchImpl })
          return usageWindows(metering, { accountId: creds.oid })
        } catch (error) {
          return {
            error: error?.message ?? String(error),
            ...(error?.signIn ? { signIn: error.signIn } : {}),
            windows: [],
          }
        }
      },
    },
  }
}

// ---- OpenAI shapes ------------------------------------------------------

function chunkLine(model, delta, { finish = null } = {}) {
  return `data: ${JSON.stringify({
    id: `chatcmpl-m365-${Date.now().toString(36)}`,
    object: "chat.completion.chunk",
    created: Math.floor(Date.now() / 1000),
    model,
    choices: [{ index: 0, delta, finish_reason: finish }],
  })}\n\n`
}

function estimateTokens(chars) {
  return Math.max(1, Math.ceil(chars / 4))
}

function completionBody(model, text, promptChars, { toolCalls = null } = {}) {
  const promptTokens = estimateTokens(promptChars)
  const hasCalls = Array.isArray(toolCalls) && toolCalls.length > 0
  const measured = hasCalls ? JSON.stringify(toolCalls).length : text.length
  const completionTokens = estimateTokens(measured)
  const message = hasCalls
    ? { role: "assistant", content: null, tool_calls: toolCalls }
    : { role: "assistant", content: text }
  return {
    id: `chatcmpl-m365-${Date.now().toString(36)}`,
    object: "chat.completion",
    created: Math.floor(Date.now() / 1000),
    model,
    choices: [{ index: 0, message, finish_reason: hasCalls ? "tool_calls" : "stop" }],
    usage: {
      prompt_tokens: promptTokens,
      completion_tokens: completionTokens,
      total_tokens: promptTokens + completionTokens,
    },
  }
}

function streamResponse({ model, promptChars, run, parseReply = null }) {
  const encoder = new TextEncoder()
  return new Response(
    new ReadableStream({
      async start(controller) {
        let closed = false
        const send = (text) => {
          if (closed) return
          try {
            controller.enqueue(encoder.encode(text))
          } catch {
            closed = true
          }
        }
        let started = false
        try {
          const result = await run((delta) => {
            if (parseReply || !delta) return
            if (!started) {
              send(chunkLine(model, { role: "assistant", content: "" }))
              started = true
            }
            send(chunkLine(model, { content: delta }))
          })
          if (parseReply) {
            // Tool replies must be buffered to decide whether the reply is a
            // tool call envelope or a JSON-wrapped assistant message.
            const reply = parseReply(result?.text ?? "")
            if (reply.calls.length) {
              const openaiCalls = toOpenAIToolCalls(reply.calls)
              send(chunkLine(model, { role: "assistant", content: null }))
              openaiCalls.forEach((call, index) => {
                send(
                  chunkLine(model, {
                    tool_calls: [
                      {
                        index,
                        id: call.id,
                        type: "function",
                        function: call.function,
                      },
                    ],
                  }),
                )
              })
              send(chunkLine(model, {}, { finish: "tool_calls" }))
            } else {
              send(chunkLine(model, { role: "assistant", content: "" }))
              if (reply.text) send(chunkLine(model, { content: reply.text }))
              send(chunkLine(model, {}, { finish: "stop" }))
            }
          } else {
            if (!started) send(chunkLine(model, { role: "assistant", content: "" }))
            send(chunkLine(model, {}, { finish: "stop" }))
          }
          send("data: [DONE]\n\n")
        } catch (error) {
          send(
            `data: ${JSON.stringify({
              error: { message: error?.message ?? String(error), type: "m365_copilot_error" },
            })}\n\n`,
          )
          send("data: [DONE]\n\n")
        } finally {
          closed = true
          try {
            controller.close()
          } catch {
            /* already closed */
          }
        }
      },
    }),
    {
      status: 200,
      headers: {
        "content-type": "text/event-stream; charset=utf-8",
        "cache-control": "no-cache",
        "x-accel-buffering": "no",
      },
    },
  )
}

function errorResponse(error) {
  const status = Number.isFinite(error?.status) ? error.status : 502
  const headers = { "content-type": "application/json" }
  if (error?.signIn) headers["x-magpie-sign-in"] = error.signIn
  const passthrough = PASS_THROUGH.has(status)
  return new Response(
    JSON.stringify({
      error: {
        message: error?.message ?? String(error),
        type: error?.signIn ? "authentication_error" : "m365_copilot_error",
        ...(error?.code !== undefined ? { code: error.code } : {}),
      },
    }),
    { status: passthrough ? status : 502, headers },
  )
}

export const M365CopilotPlugin = async (input = {}) => createPlugin(input)

export const _internal = {
  createPlugin,
  accountsOf,
  chunkLine,
  completionBody,
  errorResponse,
  randomUUID,
}

export default { id: ID, server: M365CopilotPlugin }
