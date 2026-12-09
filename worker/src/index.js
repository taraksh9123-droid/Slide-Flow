const GROQ_URL = 'https://api.groq.com/openai/v1/chat/completions';
const ALLOWED_MODELS = new Set(['openai/gpt-oss-120b', 'openai/gpt-oss-20b']);
const WEB_SEARCH_MODELS = ALLOWED_MODELS;
const MAX_REQUEST_BYTES = 128 * 1024;
const MAX_MESSAGE_LENGTH = 40000;
const MAX_COMPLETION_TOKENS = 6000;

function jsonResponse(body, status, headers = {}) {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'Content-Type': 'application/json; charset=utf-8', ...headers }
  });
}

function allowedOrigins(env) {
  return (env.ALLOWED_ORIGINS || '')
    .split(',')
    .map(origin => origin.trim())
    .filter(Boolean);
}

function corsHeaders(origin) {
  return {
    'Access-Control-Allow-Origin': origin,
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Max-Age': '86400',
    'Vary': 'Origin'
  };
}

async function readJsonBody(request) {
  const reader = request.body?.getReader();
  if (!reader) throw new Error('Request body must be valid JSON.');
  const chunks = [];
  let totalBytes = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    totalBytes += value.byteLength;
    if (totalBytes > MAX_REQUEST_BYTES) {
      await reader.cancel();
      throw new RangeError('Request is too large.');
    }
    chunks.push(value);
  }
  const bytes = new Uint8Array(totalBytes);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return JSON.parse(new TextDecoder().decode(bytes));
}

export default {
  async fetch(request, env) {
    const origin = request.headers.get('Origin');
    const origins = allowedOrigins(env);
    if (!origin || !origins.includes(origin)) {
      return jsonResponse({ error: { message: 'Origin is not allowed.' } }, 403);
    }

    const headers = corsHeaders(origin);
    const url = new URL(request.url);
    if (url.pathname !== '/chat/completions') {
      return jsonResponse({ error: { message: 'Not found.' } }, 404, headers);
    }
    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers });
    }
    if (request.method !== 'POST') {
      return jsonResponse({ error: { message: 'Method not allowed.' } }, 405, headers);
    }
    if (!env.GROQ_API_KEY) {
      return jsonResponse({ error: { message: 'AI service is not configured.' } }, 503, headers);
    }

    const contentLength = Number(request.headers.get('Content-Length') || 0);
    if (contentLength > MAX_REQUEST_BYTES) {
      return jsonResponse({ error: { message: 'Request is too large.' } }, 413, headers);
    }

    let input;
    try {
      input = await readJsonBody(request);
    } catch (error) {
      const tooLarge = error instanceof RangeError;
      return jsonResponse(
        { error: { message: tooLarge ? error.message : 'Request body must be valid JSON.' } },
        tooLarge ? 413 : 400,
        headers
      );
    }

    if (!input || typeof input !== 'object' || !ALLOWED_MODELS.has(input.model)) {
      return jsonResponse({ error: { message: 'A supported model is required.' } }, 400, headers);
    }
    if (!Array.isArray(input.messages) || input.messages.length < 1 || input.messages.length > 20) {
      return jsonResponse({ error: { message: 'Provide between 1 and 20 messages.' } }, 400, headers);
    }
    const validRoles = new Set(['system', 'developer', 'user', 'assistant']);
    if (input.messages.some(message =>
      !message || !validRoles.has(message.role) ||
      typeof message.content !== 'string' || message.content.length > MAX_MESSAGE_LENGTH
    )) {
      return jsonResponse({ error: { message: 'Messages have an invalid role or content.' } }, 400, headers);
    }
    if (input.messages.reduce((total, message) => total + message.content.length, 0) > MAX_REQUEST_BYTES) {
      return jsonResponse({ error: { message: 'Combined message content is too large.' } }, 413, headers);
    }

    const webSearch = input.web_search === true;
    if (webSearch && !WEB_SEARCH_MODELS.has(input.model)) {
      return jsonResponse({ error: { message: 'The selected model does not support web search.' } }, 400, headers);
    }
    if (input.response_format && (
      input.response_format.type !== 'json_object' || webSearch
    )) {
      return jsonResponse({ error: { message: 'JSON mode is supported only without web search.' } }, 400, headers);
    }

    const maxCompletionTokens = Number(input.max_completion_tokens);
    if (!Number.isInteger(maxCompletionTokens) || maxCompletionTokens < 1 || maxCompletionTokens > MAX_COMPLETION_TOKENS) {
      return jsonResponse({ error: { message: 'max_completion_tokens must be between 1 and 6000.' } }, 400, headers);
    }

    const payload = {
      model: input.model,
      messages: input.messages.map(({ role, content }) => ({ role, content })),
      temperature: webSearch ? 1 : Number(input.temperature ?? 0.65),
      max_completion_tokens: webSearch ? Math.min(maxCompletionTokens, 2048) : maxCompletionTokens,
      ...(webSearch ? { tool_choice: 'required', tools: [{ type: 'browser_search' }] } : {}),
      ...(input.response_format ? { response_format: { type: 'json_object' } } : {})
    };
    if (!Number.isFinite(payload.temperature) || payload.temperature < 0 || payload.temperature > 2) {
      return jsonResponse({ error: { message: 'Temperature must be between 0 and 2.' } }, 400, headers);
    }

    try {
      const response = await fetch(GROQ_URL, {
        method: 'POST',
        headers: {
          'Authorization': `Bearer ${env.GROQ_API_KEY}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(payload)
      });
      return new Response(response.body, {
        status: response.status,
        headers: {
          ...headers,
          'Content-Type': response.headers.get('Content-Type') || 'application/json; charset=utf-8',
          'Cache-Control': 'no-store'
        }
      });
    } catch {
      return jsonResponse({ error: { message: 'Could not reach the AI provider.' } }, 502, headers);
    }
  }
};
