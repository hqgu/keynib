// 用量与上下文窗口：缓存字段解析、stream_options 回退、上限查找
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readSSE } from '../src/http.ts';
import { anthropicChat, parseAnthropicStream } from '../src/anthropic.ts';
import { openaiChat, parseOpenAIStream } from '../src/openai.ts';
import { contextFromModelInfo, fetchContextWindow, guessContextWindow } from '../src/context.ts';

function sse(lines: string[]): Response {
  const enc = new TextEncoder();
  return new Response(new ReadableStream({ start(c) { for (const l of lines) c.enqueue(enc.encode(l)); c.close(); } }));
}
const data = (o: unknown) => `data: ${JSON.stringify(o)}\n\n`;

test('Anthropic：上下文 = 未缓存 + 读缓存 + 写缓存，并记录命中', async () => {
  const r = await parseAnthropicStream(
    readSSE(sse([
      data({ type: 'message_start', message: { usage: { input_tokens: 100, cache_read_input_tokens: 9000, cache_creation_input_tokens: 900 } } }),
      data({ type: 'message_delta', delta: { stop_reason: 'end_turn' }, usage: { output_tokens: 50 } }),
    ])),
  );
  assert.deepEqual(r.usage, { inputTokens: 10000, cacheReadTokens: 9000, outputTokens: 50 });
});

test('OpenAI 兼容：cached_tokens 与 DeepSeek 的 prompt_cache_hit_tokens', async () => {
  const a = await parseOpenAIStream(readSSE(sse([data({ choices: [], usage: { prompt_tokens: 2000, completion_tokens: 10, prompt_tokens_details: { cached_tokens: 1500 } } }), 'data: [DONE]\n\n'])));
  assert.deepEqual(a.usage, { inputTokens: 2000, outputTokens: 10, cacheReadTokens: 1500 });
  const b = await parseOpenAIStream(readSSE(sse([data({ choices: [], usage: { prompt_tokens: 800, completion_tokens: 5, prompt_cache_hit_tokens: 640 } }), 'data: [DONE]\n\n'])));
  assert.equal(b.usage.cacheReadTokens, 640);
  const c = await parseOpenAIStream(readSSE(sse([data({ choices: [], usage: { prompt_tokens: 800, completion_tokens: 5 } }), 'data: [DONE]\n\n'])));
  assert.equal(c.usage.cacheReadTokens, undefined);
});

test('OpenAI 兼容：请求 stream_options；被 400 拒绝则去掉重试，之后不再带', async () => {
  const bodies: any[] = [];
  const orig = globalThis.fetch;
  globalThis.fetch = (async (_url: string, init: RequestInit) => {
    const b = JSON.parse(String(init.body));
    bodies.push(b);
    if (b.stream_options) return new Response(JSON.stringify({ error: { message: 'unknown field stream_options' } }), { status: 400 });
    return sse([data({ choices: [{ delta: { content: 'ok' } }] }), 'data: [DONE]\n\n']);
  }) as any;
  try {
    const conn = { protocol: 'openai' as const, baseUrl: 'https://gw.example/v1', apiKey: 'k' };
    const r1 = await openaiChat(conn, { model: 'm', system: 's', messages: [{ role: 'user', content: 'hi' }] });
    assert.equal(r1.content, 'ok');
    assert.deepEqual(bodies.map((b) => !!b.stream_options), [true, false]);
    await openaiChat(conn, { model: 'm', system: 's', messages: [{ role: 'user', content: 'hi' }] });
    assert.equal(bodies.length, 3);
    assert.equal(bodies[2].stream_options, undefined);
  } finally {
    globalThis.fetch = orig;
  }
});

test('上下文上限：请求失败返回 undefined（不缓存），与"响应里没有上限"（null）区分', async () => {
  const orig = globalThis.fetch;
  globalThis.fetch = (async () => new Response('err', { status: 503 })) as any;
  try {
    assert.equal(await fetchContextWindow({ protocol: 'openai', baseUrl: 'https://x/v1', apiKey: 'k' }, 'm'), undefined);
  } finally {
    globalThis.fetch = orig;
  }
});

test('上下文上限：对照表只认已知型号族，未知返回 undefined', () => {
  assert.equal(guessContextWindow('claude-sonnet-4-5'), 200_000);
  assert.equal(guessContextWindow('openai/gpt-4o-mini'), 128_000);
  assert.equal(guessContextWindow('gemini-4-hydrogen'), undefined);
  assert.equal(guessContextWindow('deepseek-chat'), undefined);
  assert.equal(contextFromModelInfo({ id: 'x', context_length: 131072 }), 131072);
  assert.equal(contextFromModelInfo({ name: 'models/g', inputTokenLimit: 1048576, outputTokenLimit: 65536 }), 1048576);
  assert.equal(contextFromModelInfo({ id: 'x' }), undefined);
});

test('上下文上限：Gemini 查原生接口，其他兼容端点查 /models', async () => {
  const urls: string[] = [];
  const orig = globalThis.fetch;
  globalThis.fetch = (async (url: string) => {
    urls.push(url);
    if (url.includes('generativelanguage')) return new Response(JSON.stringify({ inputTokenLimit: 1048576 }));
    return new Response(JSON.stringify({ data: [{ id: 'a' }, { id: 'qwen', context_length: 32768 }] }));
  }) as any;
  try {
    assert.equal(await fetchContextWindow({ protocol: 'openai', baseUrl: 'https://generativelanguage.googleapis.com/v1beta/openai', apiKey: 'k' }, 'gemini-x'), 1048576);
    assert.equal(urls[0], 'https://generativelanguage.googleapis.com/v1beta/models/gemini-x');
    assert.equal(await fetchContextWindow({ protocol: 'openai', baseUrl: 'https://router.example/api/v1/', apiKey: 'k' }, 'qwen'), 32768);
    assert.equal(urls[1], 'https://router.example/api/v1/models');
    assert.equal(await fetchContextWindow({ protocol: 'openai', baseUrl: 'https://router.example/api/v1', apiKey: 'k' }, 'a'), null);
  } finally {
    globalThis.fetch = orig;
  }
});

test('推理强度：OpenAI 兼容发 reasoning_effort；被拒时先去掉它（保留 stream_options），并按模型记住', async () => {
  const bodies: any[] = [];
  const orig = globalThis.fetch;
  globalThis.fetch = (async (_u: string, init: RequestInit) => {
    const b = JSON.parse(String(init.body));
    bodies.push(b);
    if (b.reasoning_effort) return new Response('{"error":{"message":"reasoning_effort not supported"}}', { status: 400 });
    return sse([data({ choices: [{ delta: { content: 'ok' } }] }), 'data: [DONE]\n\n']);
  }) as any;
  try {
    const conn = { protocol: 'openai' as const, baseUrl: 'https://e.example/v1', apiKey: 'k' };
    const req = { model: 'gpt-4o', effort: 'high' as const, system: 's', messages: [{ role: 'user' as const, content: 'hi' }] };
    await openaiChat(conn, req);
    assert.equal(bodies[0].reasoning_effort, 'high');
    assert.equal(bodies[1].reasoning_effort, undefined);
    assert.ok(bodies[1].stream_options, 'stream_options 不应被连带去掉');
    await openaiChat(conn, req);
    assert.equal(bodies.length, 3);
    assert.equal(bodies[2].reasoning_effort, undefined);
    // 换一个模型则仍会发送
    await openaiChat(conn, { ...req, model: 'o4-mini' });
    assert.equal(bodies[3].reasoning_effort, 'high');
  } finally {
    globalThis.fetch = orig;
  }
});

test('推理强度：Anthropic 发 output_config.effort；自动档不发送', async () => {
  const bodies: any[] = [];
  const orig = globalThis.fetch;
  globalThis.fetch = (async (_u: string, init: RequestInit) => {
    bodies.push(JSON.parse(String(init.body)));
    return sse([data({ type: 'message_start', message: { usage: { input_tokens: 1 } } })]);
  }) as any;
  try {
    const conn = { protocol: 'anthropic' as const, baseUrl: 'https://a.example/v1', apiKey: 'k' };
    await anthropicChat(conn, { model: 'claude-x', effort: 'low', system: 's', messages: [{ role: 'user', content: 'hi' }] });
    await anthropicChat(conn, { model: 'claude-x', system: 's', messages: [{ role: 'user', content: 'hi' }] });
    assert.deepEqual(bodies[0].output_config, { effort: 'low' });
    assert.equal(bodies[1].output_config, undefined);
  } finally {
    globalThis.fetch = orig;
  }
});

test('可选参数回退：去掉后仍然 400（别的原因），不误记为不支持', async () => {
  const bodies: any[] = [];
  const orig = globalThis.fetch;
  globalThis.fetch = (async (_u: string, init: RequestInit) => {
    bodies.push(JSON.parse(String(init.body)));
    return new Response('{"error":{"message":"bad messages"}}', { status: 400 });
  }) as any;
  try {
    const conn = { protocol: 'openai' as const, baseUrl: 'https://bad.example/v1', apiKey: 'k' };
    const req = { model: 'm', effort: 'medium' as const, system: 's', messages: [{ role: 'user' as const, content: 'hi' }] };
    await assert.rejects(() => openaiChat(conn, req));
    const n = bodies.length;
    await assert.rejects(() => openaiChat(conn, req));
    assert.equal(bodies[n].reasoning_effort, 'medium', '首次请求仍应带上推理强度');
    assert.ok(bodies[n].stream_options);
  } finally {
    globalThis.fetch = orig;
  }
});
