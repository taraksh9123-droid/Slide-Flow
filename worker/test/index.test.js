import test from 'node:test';
import assert from 'node:assert/strict';
import worker from '../src/index.js';

const env = {
  ALLOWED_ORIGINS: 'https://slides.example,http://localhost:5173',
  GROQ_API_KEY: 'test-secret'
};

function request(body, options = {}) {
  return new Request('https://worker.example/chat/completions', {
    method: options.method || 'POST',
    headers: {
      Origin: options.origin || 'https://slides.example',
      ...(body === undefined ? {} : { 'Content-Type': 'application/json' })
    },
    body: body === undefined ? undefined : JSON.stringify(body)
  });
}

test('rejects requests from origins that are not configured', async () => {
  const response = await worker.fetch(request({}, { origin: 'https://untrusted.example' }), env);
  assert.equal(response.status, 403);
});

test('answers valid preflight requests without contacting Groq', async () => {
  const response = await worker.fetch(request(undefined, { method: 'OPTIONS' }), env);
  assert.equal(response.status, 204);
  assert.equal(response.headers.get('Access-Control-Allow-Origin'), 'https://slides.example');
});

test('rejects unsupported models before forwarding', async () => {
  const response = await worker.fetch(request({
    model: 'not-allowed',
    messages: [{ role: 'user', content: 'hello' }],
    max_completion_tokens: 100
  }), env);
  assert.equal(response.status, 400);
});

test('forwards supported requests with the server-side key and browser search tool', async () => {
  const originalFetch = globalThis.fetch;
  let upstreamRequest;
  globalThis.fetch = async (url, options) => {
    upstreamRequest = { url, options };
    return Response.json({ choices: [{ message: { content: 'Research result' } }] });
  };
  try {
    const response = await worker.fetch(request({
      model: 'openai/gpt-oss-120b',
      messages: [{ role: 'user', content: 'Find current facts' }],
      max_completion_tokens: 3000,
      web_search: true
    }), env);
    const payload = JSON.parse(upstreamRequest.options.body);
    assert.equal(response.status, 200);
    assert.equal(upstreamRequest.url, 'https://api.groq.com/openai/v1/chat/completions');
    assert.equal(upstreamRequest.options.headers.Authorization, 'Bearer test-secret');
    assert.deepEqual(payload.tools, [{ type: 'browser_search' }]);
    assert.equal(payload.max_completion_tokens, 2048);
  } finally {
    globalThis.fetch = originalFetch;
  }
});
