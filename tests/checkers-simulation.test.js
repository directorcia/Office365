const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const htmlPath = path.join(__dirname, "..", "docs", "checkers-simulation.html");
const indexPath = path.join(__dirname, "..", "docs", "index.html");
const readmePath = path.join(__dirname, "..", "README.md");
const html = fs.readFileSync(htmlPath, "utf8");
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
const simulation = scripts.at(-1)[1];

function loadApi() {
  const sandbox = {
    window: {},
    document: {
      lastModified: "2026-12-09T12:00:00Z",
      getElementById() { return null; }
    },
    console
  };
  sandbox.window = sandbox.window;
  vm.runInNewContext(simulation, sandbox, { filename: "checkers-simulation.html" });
  assert.ok(sandbox.window.__CHECKERS_SIM__, "rules engine is exported for headless play");
  return sandbox.window.__CHECKERS_SIM__;
}

const api = loadApi();

function loadPage(mode, fetchImpl) {
  const elements = new Map();
  const downloads = [];
  const blobs = new Map();
  let nextBlobId = 1;
  class Element {
    constructor(tag = "div") {
      this.tag = tag;
      this.children = [];
      this.dataset = {};
      this.listeners = new Map();
      this.value = "";
      this.textContent = "";
    }
    set id(value) { elements.set(value, this); }
    get childElementCount() { return this.children.length; }
    get options() { return this.children; }
    appendChild(child) {
      this.children.push(child);
      if (this.tag === "select" && !this.value) this.value = child.value;
      return child;
    }
    append(...children) { children.forEach((child) => this.appendChild(child)); }
    prepend(child) { this.children.unshift(child); }
    replaceChildren(...children) { this.children = children; }
    setAttribute() {}
    querySelector() { return null; }
    click() {
      if (this.tag === "a" && this.download) {
        downloads.push({ filename: this.download, blob: blobs.get(this.href) });
      }
      this.emit("click");
    }
    reportValidity() { return this.disabled || !this.required || Boolean(this.value); }
    addEventListener(name, callback) {
      if (!this.listeners.has(name)) this.listeners.set(name, []);
      this.listeners.get(name).push(callback);
    }
    emit(name) { for (const callback of this.listeners.get(name) || []) callback({ preventDefault() {} }); }
  }
  for (const match of html.matchAll(/<([a-z][\w-]*)\b[^>]*\bid="([^"]+)"[^>]*>/gi)) {
    const element = new Element(match[1]);
    element.id = match[2];
  }
  const values = {
    "play-mode": mode, scenario: "standard", difficulty: "beginner", seed: "verification-test", "sim-speed": "600",
    "black-strategy": "positional", "red-strategy": "positional", depth: "2",
    "no-progress-limit": "80", "max-plies": "400", "first-player": "black",
    "black-controller": "engine", "red-controller": "engine"
  };
  for (const [id, value] of Object.entries(values)) elements.get(id).value = value;
  const timers = new Map();
  let nextTimer = 1;
  const mockURL = {
    createObjectURL(blob) {
      const url = "blob:mock-" + (nextBlobId++);
      blobs.set(url, blob);
      return url;
    },
    revokeObjectURL(url) { blobs.delete(url); }
  };
  const sandbox = {
    window: { location: { search: "" }, Blob, URL: mockURL },
    document: {
      lastModified: "2026-12-10T12:00:00Z",
      getElementById: (id) => elements.get(id),
      createElement: (tag) => new Element(tag),
      querySelectorAll: () => []
    },
    Blob, URL: mockURL, URLSearchParams, AbortController, console,
    fetch: fetchImpl,
    setTimeout(callback, delay) { const id = nextTimer++; timers.set(id, { callback, delay }); return id; },
    clearTimeout(id) { timers.delete(id); }
  };
  vm.runInNewContext(simulation, sandbox, { filename: "checkers-simulation.html" });
  return { get: (id) => elements.get(id), timers, downloads };
}

function notations(game) {
  return Array.from(api.legalMoves(game), (move) => move.notation).sort();
}

function countPieces(game) {
  let total = 0;
  for (const row of game.board) {
    for (const cell of row) if (cell) total += 1;
  }
  return total;
}

function assertDarkSquaresAndCrowning(game) {
  for (let r = 0; r < 8; r++) {
    for (let c = 0; c < 8; c++) {
      const cell = game.board[r][c];
      if (!cell) continue;
      assert.equal((r + c) % 2, 1, "piece left the dark squares at " + api.squareName(r, c));
      if (cell === "b") assert.notEqual(r, 0, "black man reached the king row without crowning");
      if (cell === "r") assert.notEqual(r, 7, "red man reached the king row without crowning");
    }
  }
}

function replay(summary) {
  let game = api.createGame({
    firstPlayer: summary.firstPlayer,
    noProgressLimit: summary.noProgressLimit,
    maxPlies: summary.maxPlies
  });
  assert.equal(game.result, null);
  for (const notation of summary.history) {
    const moves = api.legalMoves(game);
    assert.ok(moves.length > 0, "no legal move when history played " + notation);
    const captureAvailable = moves.some((move) => move.captures.length > 0);
    const chosen = moves.find((move) => move.notation === notation);
    assert.ok(chosen, "history left the rules engine at " + notation);
    if (captureAvailable) {
      assert.ok(chosen.captures.length > 0, "quiet move played while a capture was available: " + notation);
    }
    const before = countPieces(game);
    const previous = game;
    game = api.applyMove(game, chosen);
    assert.equal(countPieces(previous), before, "applyMove mutated the prior position");
    assert.equal(countPieces(game), before - chosen.captures.length);
    assertDarkSquaresAndCrowning(game);
  }
  assert.ok(game.result, "replay did not finish");
  assert.equal(game.result.type, summary.result);
  assert.equal(game.result.reason, summary.reason);
  assert.equal(game.ply, summary.plies);
}

test("the simulation script parses", () => {
  assert.equal(scripts.length >= 2, true);
  const parsed = new vm.Script(simulation, { filename: "checkers-simulation.html" });
  assert.ok(parsed);
  assert.equal(api.RULESET, "english-american-8x8");
});

test("page follows the docs simulator theme and makes no tenant calls", () => {
  assert.ok(html.includes('new URLSearchParams(window.location.search).get("scoutTheme")'));
  assert.ok(html.includes('html[data-theme="dark"]'));
  assert.ok(html.includes("--cp-accent: #b11f4b;"));
  assert.ok(html.includes("--cp-accent: #fd8ea1;"));
  assert.ok(html.includes('id="move-counter"'));
  assert.ok(html.includes('id="seed"'));
  assert.ok(html.includes('id="sim-speed"'));
  assert.ok(html.includes("no Microsoft 365 tenant"));

  const styleMatch = html.match(/<style>([\s\S]*?)<\/style>/);
  assert.ok(styleMatch, "style block exists");
  const withoutThemeVars = styleMatch[1]
    .replace(/:root\s*\{[\s\S]*?\}/, "")
    .replace(/html\[data-theme="dark"\]\s*\{[\s\S]*?\}/, "");
  assert.equal(/#[0-9a-fA-F]{3,8}\b/.test(withoutThemeVars), false, "No hardcoded hex colors in component CSS");
  assert.equal(/\b(?:rgb|hsl)a?\(/.test(withoutThemeVars), false, "No hardcoded rgb/hsl colors in component CSS");

  assert.equal(/XMLHttpRequest|WebSocket|EventSource/.test(html), false);
  assert.equal(/graph\.microsoft|login\.microsoftonline|Invoke-WebRequest|Invoke-RestMethod|Connect-MgGraph/i.test(html), false);
});

test("LLM prompts contain the board, rules, draw state, history, and only legal complete choices", () => {
  const game = api.createGame({
    board: ["........", "r.......", ".....r..", "........", "...r....", "..b.....", "........", "........"],
    turn: "black"
  });
  const prompt = api.buildLLMPrompt(game, [{ notation: "a7-b6" }]);
  assert.ok(prompt.includes(api.formatBoard(game.board)));
  assert.match(prompt, /Captures are mandatory/);
  assert.match(prompt, /Crowning ends the turn/);
  assert.match(prompt, /Quiet plies: 0\/80/);
  assert.match(prompt, /repetition counts/);
  assert.match(prompt, /Move history: a7-b6/);
  assert.match(prompt, /Legal complete moves: c3xe5xg7\n/);
  assert.equal(api.parseLLMMove(game, '{"move":"c3xe5xg7"}').captures.length, 2);
  for (const reply of ['{"move":"c3xe5"}', '{"move":"c3-b4"}', '{"move":7}', '{"move":', "I choose c3xe5xg7"]) {
    assert.throws(() => api.parseLLMMove(game, reply), /No move was played/);
  }
  assert.equal(game.ply, 0);
});

test("all LLM adapters send the exact prompt with separate credentials and validate the reply", async () => {
  const game = api.createGame();
  const prompt = api.buildLLMPrompt(game);
  for (const provider of Object.keys(api.LLM_PROVIDERS)) {
    const config = { provider, model: api.LLM_PROVIDERS[provider].model, apiKey: "test-key-not-real" };
    const controller = new AbortController();
    let reply;
    let called = false;
    const move = await api.requestLLMMove(game, config, prompt, controller.signal, (text) => { reply = text; }, async (url, options) => {
      called = true;
      assert.equal(options.signal, controller.signal);
      assert.equal(options.credentials, "omit");
      assert.equal(options.redirect, "error");
      assert.equal(url.includes(config.apiKey), false);
      assert.equal(options.body.includes(config.apiKey), false);
      const body = JSON.parse(options.body);
      if (provider === "openai") {
        assert.equal(body.max_tokens, undefined, "OpenAI reasoning models reject the legacy token parameter");
        assert.equal(body.max_completion_tokens, 4096, "OpenAI budget includes reasoning as well as the reply");
      } else if (provider === "anthropic") {
        assert.equal(body.max_tokens, 8192, "Anthropic budget includes adaptive thinking as well as the reply");
      } else if (provider !== "gemini") {
        assert.equal(body.max_tokens, 256, "other chat providers keep their existing token parameter");
      }
      const sentPrompt = provider === "gemini" ? body.contents[0].parts[0].text : body.messages[0].content;
      assert.equal(sentPrompt, prompt);
      const keyHeader = provider === "gemini" ? "x-goog-api-key" : provider === "anthropic" ? "x-api-key" : "Authorization";
      assert.ok(options.headers[keyHeader].includes(config.apiKey));
      const text = '{"move":"c3-d4"}';
      const data = provider === "anthropic" ? { content: [{ type: "text", text }] }
        : provider === "gemini" ? { candidates: [{ content: { parts: [{ text: "hidden reasoning", thought: true }, { text }] } }] }
        : { choices: [{ message: { content: text } }] };
      return { ok: true, json: async () => data };
    });
    assert.equal(called, true);
    assert.equal(reply, '{"move":"c3-d4"}');
    assert.equal(move.notation, "c3-d4");
    assert.equal(api.applyMove(game, move).turn, "red");
  }
  assert.equal(game.ply, 0, "requests cannot mutate the game before the caller accepts the move");
});

test("Grok (xAI) and Groq use distinct verified provider defaults", () => {
  assert.equal(api.LLM_PROVIDERS.xai.label, "Grok (xAI)");
  assert.equal(api.LLM_PROVIDERS.xai.model, "grok-4.5");
  assert.equal(api.LLM_PROVIDERS.xai.url, "https://api.x.ai/v1/chat/completions");
  assert.equal(api.LLM_PROVIDERS.groq.model, "llama-3.3-70b-versatile");
  assert.equal(api.LLM_PROVIDERS.groq.url, "https://api.groq.com/openai/v1/chat/completions");

  const request = api.buildLLMRequest(
    { provider: "xai", model: api.LLM_PROVIDERS.xai.model, apiKey: "xai-test-key" },
    "test prompt",
    api.createGame()
  );
  assert.equal(request.url, "https://api.x.ai/v1/chat/completions");
  assert.equal(request.headers.Authorization, "Bearer xai-test-key");
  assert.equal(request.body.model, "grok-4.5");
});

test("verification prevents sending a Grok model and key to Groq", async () => {
  let calls = 0;
  const { get } = loadPage("human-black", async () => { calls++; });
  get("red-controller").value = "llm";
  get("red-controller").emit("change");
  get("red-provider").value = "groq";
  get("red-provider").emit("change");
  get("red-model").value = "grok-4.5";
  get("red-apiKey").value = "xai-test-key";
  get("red-verify-api").emit("click");
  await new Promise(setImmediate);
  assert.equal(calls, 0);
  assert.equal(get("red-api-status").dataset.state, "failed");
  assert.match(get("red-api-status").textContent, /Select Grok \(xAI\).*No request was sent/);
});

test("LLM failures surface without making a move or leaking credentials", async () => {
  const game = api.createGame();
  const config = { provider: "openai", model: "test-model", apiKey: "test-key-not-real" };
  const prompt = api.buildLLMPrompt(game);
  const replies = [];
  const request = (fetchImpl) => api.requestLLMMove(game, config, prompt, undefined, (reply) => replies.push(reply), fetchImpl);
  await assert.rejects(request(async () => ({ ok: false, status: 401, json: () => { throw new Error(config.apiKey); } })), /HTTP 401/);
  await assert.rejects(request(async () => { throw new Error(config.apiKey); }), /connectivity.*CORS/);
  await assert.rejects(request(async () => ({ ok: true, json: async () => { throw new Error(config.apiKey); } })), /invalid JSON/);
  for (const data of [{}, { choices: [{ message: { content: null } }] }]) {
    await assert.rejects(request(async () => ({ ok: true, json: async () => data })), /no text reply/);
  }
  await assert.rejects(request(async () => ({
    ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"a1-h8"}' } }] })
  })), /legal complete move/);
  assert.deepEqual(replies, ['{"move":"a1-h8"}'], "illegal text is available for debugging, never applied");
  let called = false;
  await assert.rejects(api.requestLLMMove(game, { ...config, apiKey: "" }, prompt, undefined, () => {}, async () => { called = true; }), /API key/);
  assert.equal(called, false);
  assert.equal(game.ply, 0);
});

test("OpenAI LLM reasoning requests avoid the unsupported max_tokens parameter", async () => {
  const game = api.createGame();
  for (const model of ["gpt-6-luna", "gpt-4.1-mini"]) {
    const config = { provider: "openai", model, apiKey: "test-key-not-real" };
    const move = await api.requestLLMMove(game, config, api.buildLLMPrompt(game), undefined, () => {}, async (_url, options) => {
      const body = JSON.parse(options.body);
      if ("max_tokens" in body) return { ok: false, status: 400, json: async () => ({ error: { message: "Unsupported parameter: max_tokens", param: "max_tokens" } }) };
      assert.equal(body.model, model);
      assert.ok(body.max_completion_tokens >= 1024, "budget leaves space for reasoning before the short move reply");
      return { ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"c3-d4"}' } }] }) };
    });
    assert.equal(move.notation, "c3-d4");
  }
});

test("Anthropic LLM requests constrain JSON output, handle thinking blocks and stop reasons, and parse wrapped JSON", async () => {
  assert.equal(api.LLM_PROVIDERS.anthropic.model, "claude-sonnet-4-6");
  const game = api.createGame({
    board: ["........", "r.......", ".....r..", "........", "...r....", "..b.....", "........", "........"],
    turn: "black"
  });
  const expected = Array.from(api.legalMoves(game), (move) => move.notation);
  const prompt = api.buildLLMPrompt(game);
  for (const model of ["claude-sonnet-4-6", "claude-sonnet-5-5"]) {
    const config = { provider: "anthropic", model, apiKey: "test-key-not-real" };
    const move = await api.requestLLMMove(game, config, prompt, undefined, () => {}, async (_url, options) => {
      const body = JSON.parse(options.body);
      assert.equal(body.model, model);
      assert.equal(body.max_tokens, 8192);
      assert.equal(body.output_config.format.type, "json_schema");
      const schema = body.output_config.format.schema;
      assert.deepEqual(schema.properties.move.enum, expected);
      assert.deepEqual(schema.required, ["move"]);
      assert.equal(schema.additionalProperties, false);
      return {
        ok: true,
        json: async () => ({
          stop_reason: "end_turn",
          content: [
            { type: "thinking", thinking: "Mandatory double jump available.", signature: "sig-1" },
            { type: "text", text: JSON.stringify({ move: expected[0].toUpperCase() }) }
          ]
        })
      };
    });
    assert.equal(move.notation, expected[0], "canonical lowercase legal move returned even when enum casing varies");
    assert.equal(game.ply, 0);
  }

  const config = { provider: "anthropic", model: "claude-sonnet-5-5", apiKey: "test-key-not-real" };
  await assert.rejects(api.requestLLMMove(game, config, prompt, undefined, () => {}, async () => ({
    ok: true,
    json: async () => ({ stop_reason: "max_tokens", content: [{ type: "thinking", thinking: "Still calculating..." }] })
  })), /Anthropic reply was truncated \(max_tokens\).*No move was played/);
  await assert.rejects(api.requestLLMMove(game, config, prompt, undefined, () => {}, async () => ({
    ok: true,
    json: async () => ({ stop_reason: "refusal", content: [] })
  })), /Anthropic stopped without a completed response \(refusal\)/);

  assert.equal(api.parseLLMMove(game, 'Reasoning first:\n{"move":"c3xe5xg7"}').notation, "c3xe5xg7");
  assert.equal(api.parseLLMMove(game, 'Reasoning first:\n```json\n{"move":"C3XE5XG7"}\n```').notation, "c3xe5xg7");
});

test("Gemini LLM requests constrain JSON output to this position's complete legal moves", async () => {
  const games = [
    api.createGame(),
    api.createGame({
      board: ["........", "r.......", ".....r..", "........", "...r....", "..b.....", "........", "........"],
      turn: "black"
    })
  ];
  for (const model of ["gemini-2.5-flash", "gemini-3.8-flash"]) {
    for (const game of games) {
      const expected = Array.from(api.legalMoves(game), (move) => move.notation);
      const config = { provider: "gemini", model, apiKey: "test-key-not-real" };
      const prompt = api.buildLLMPrompt(game);
      const move = await api.requestLLMMove(game, config, prompt, undefined, () => {}, async (url, options) => {
        assert.ok(url.endsWith(model + ":generateContent"));
        const body = JSON.parse(options.body);
        assert.equal(body.contents[0].parts[0].text, prompt);
        assert.equal(body.generationConfig.responseMimeType, "application/json");
        assert.equal(body.generationConfig.maxOutputTokens, 8192);
        const schema = body.generationConfig.responseJsonSchema;
        assert.deepEqual(schema.properties.move.enum, expected);
        assert.deepEqual(schema.required, ["move"]);
        assert.equal(schema.additionalProperties, false);
        const text = JSON.stringify({ move: schema.properties.move.enum[0] });
        return { ok: true, json: async () => ({
          candidates: [{ finishReason: "STOP", content: { parts: [{ thought: true, text: "Board analysis is not the final answer." }, { text }] } }]
        }) };
      });
      assert.equal(move.notation, expected[0]);
      assert.equal(game.ply, 0);
    }
  }
});

test("Gemini LLM truncation preserves the raw reply and never plays prose or incomplete output", async () => {
  const game = api.createGame();
  const config = { provider: "gemini", model: "gemini-3.8-flash", apiKey: "test-key-not-real" };
  const prompt = api.buildLLMPrompt(game);
  for (const text of ["Wait! In the current board f8 is B! f is index", '{"move":"c3-', '{"move":"c3-d4"}', ""]) {
    const replies = [];
    await assert.rejects(api.requestLLMMove(game, config, prompt, undefined, (reply) => replies.push(reply), async () => ({
      ok: true, json: async () => ({ candidates: [{ finishReason: "MAX_TOKENS", content: { parts: [{ text }] } }] })
    })), /truncated \(MAX_TOKENS\).*No move was played/);
    assert.deepEqual(replies, text ? [text] : [], "partial output remains available for debugging");
    assert.equal(game.ply, 0);
  }
  await assert.rejects(api.requestLLMMove(game, config, prompt, undefined, () => {}, async () => ({
    ok: true, json: async () => ({ candidates: [{ finishReason: "SAFETY", content: { parts: [{ text: '{"move":"c3-d4"}' }] } }] })
  })), /without a completed response \(SAFETY\)/);
});

test("LLM HTTP errors show actionable provider details with full and masked key redaction", async () => {
  const game = api.createGame();
  const config = { provider: "openai", model: "gpt-6-luna", apiKey: "sk-test-key-not-real" };
  for (const provider of Object.keys(api.LLM_PROVIDERS)) {
    await assert.rejects(api.requestLLMMove(game, { ...config, provider }, api.buildLLMPrompt(game), undefined, () => assert.fail("HTTP errors are not move replies"), async () => ({
      ok: false, status: 400, json: async () => ({
        error: {
          message: "Unsupported parameter max_tokens. Key: " + config.apiKey + " masked: sk-test****real",
          code: "unsupported_parameter", type: "invalid_request_error", param: "max_tokens"
        }
      })
    })), (error) => {
      assert.match(error.message, /HTTP 400.*Unsupported parameter max_tokens/);
      assert.match(error.message, /unsupported_parameter.*invalid_request_error.*max_tokens/);
      assert.match(error.message, /\[redacted\]/);
      assert.equal(error.message.includes(config.apiKey), false);
      assert.equal(error.message.includes("sk-test****real"), false);
      return true;
    });
  }
  await assert.rejects(api.requestLLMMove(game, config, api.buildLLMPrompt(game), undefined, () => {}, async () => ({
    ok: false, status: 502, json: async () => { throw new Error("HTML gateway error"); }
  })), /HTTP 502.*not readable JSON/);
  await assert.rejects(api.requestLLMMove(game, config, api.buildLLMPrompt(game), undefined, () => {}, async () => ({
    ok: true, json: async () => ({ choices: [{ message: { content: "" }, finish_reason: "length" }] })
  })), /Reasoning tokens share this budget/);
  assert.equal(game.ply, 0);
});

test("per-side LLM API verification displays its prompt and tests the model without playing a move", async () => {
  for (const side of ["black", "red"]) {
    let calls = 0;
    const { get, timers } = loadPage(side === "black" ? "human-red" : "human-black", async (_url, options) => {
      calls += 1;
      const body = JSON.parse(options.body);
      assert.equal(body.model, "gpt-6-luna");
      assert.equal(body.max_tokens, undefined);
      const entry = get("llm-log").children[0];
      assert.match(entry.children[0].textContent, /API verification/);
      assert.equal(entry.children[1].textContent, body.messages[0].content, "exact prompt visible before fetch");
      const move = side === "black" ? "c3-d4" : "b6-c5";
      return { ok: true, json: async () => ({ choices: [{ message: { content: JSON.stringify({ move }) } }] }) };
    });
    const boardBefore = get("board-text").textContent;
    get(side + "-controller").value = "llm";
    get(side + "-controller").emit("change");
    get(side + "-model").value = "gpt-6-luna";
    get(side + "-verify-api").emit("click");
    assert.equal(calls, 0, "missing credentials must not send a request");
    get(side + "-apiKey").value = "dummy-verification-key";
    assert.equal(calls, 0, "selecting LLM does not make a verification request");
    get(side + "-verify-api").emit("click");
    assert.equal(get(side + "-verify-api").disabled, true, "prevent duplicate requests");
    await new Promise(setImmediate);
    assert.equal(calls, 1);
    assert.equal(get(side + "-api-status").dataset.state, "verified");
    assert.match(get(side + "-api-status").textContent, /Current game unchanged/);
    assert.equal(get("board-text").textContent, boardBefore);
    assert.equal(get("move-counter").textContent, "0");
    assert.equal(get("move-log").children.length, 0);
    assert.equal(get(side + "-verify-api").disabled, false);
    assert.equal([...timers.values()].some((timer) => timer.delay === 60000), false);
    get(side + "-model").emit("input");
    assert.match(get(side + "-api-status").textContent, /Verify again/);
    assert.notEqual(get(side + "-api-status").dataset.state, "verified");
  }
});

test("LLM API verification reports failures and ignores replies cancelled by changed credentials", async () => {
  let resolveRequest;
  let signal;
  let mode = "fail";
  const { get, timers } = loadPage("human-black", async (_url, options) => {
    signal = options.signal;
    if (mode === "fail") return { ok: false, status: 400, json: async () => ({ error: { message: "Invalid key dummy-verification-key" } }) };
    if (mode === "timeout") return new Promise((_resolve, reject) => signal.addEventListener("abort", () => reject(new Error("Aborted"))));
    return new Promise((resolve) => { resolveRequest = resolve; });
  });
  get("red-controller").value = "llm";
  get("red-controller").emit("change");
  get("red-apiKey").value = "dummy-verification-key";
  get("red-verify-api").emit("click");
  await new Promise(setImmediate);
  assert.equal(get("red-api-status").dataset.state, "failed");
  assert.match(get("red-api-status").textContent, /HTTP 400.*Invalid key \[redacted\]/);
  assert.equal(get("red-verify-api").disabled, false);
  mode = "pending";
  get("red-verify-api").emit("click");
  get("red-apiKey").value = "replacement-key";
  get("red-apiKey").emit("input");
  assert.equal(signal.aborted, true);
  resolveRequest({ ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"b6-c5"}' } }] }) });
  await new Promise(setImmediate);
  assert.match(get("red-api-status").textContent, /Verify again/);
  assert.notEqual(get("red-api-status").dataset.state, "verified");
  assert.match(get("llm-log").children[0].children[2].textContent, /Verification cancelled/);
  assert.equal(get("move-counter").textContent, "0");
  mode = "timeout";
  get("red-verify-api").emit("click");
  [...timers.values()].find((timer) => timer.delay === 60000).callback();
  await new Promise(setImmediate);
  assert.equal(get("red-api-status").dataset.state, "failed");
  assert.match(get("red-api-status").textContent, /timed out after 60 seconds/);
  assert.equal(get("red-verify-api").disabled, false);
});

test("README and docs index list the checkers simulation", () => {
  const indexHtml = fs.readFileSync(indexPath, "utf8");
  const readme = fs.readFileSync(readmePath, "utf8");
  assert.ok(indexHtml.includes('path: "checkers-simulation.html"'));
  assert.ok(indexHtml.includes('href="checkers-simulation.html"'));
  assert.ok(readme.includes("checkers-simulation.html"));
  assert.ok(readme.includes("Checkers"));
});

test("opening position has 12 men a side and the seven black moves", () => {
  const game = api.createGame();
  assert.equal(game.result, null);
  assert.equal(game.turn, "black");
  const black = game.board.flat().filter((cell) => cell === "b").length;
  const red = game.board.flat().filter((cell) => cell === "r").length;
  assert.equal(black, 12);
  assert.equal(red, 12);
  assert.deepEqual(notations(game), ["a3-b4", "c3-b4", "c3-d4", "e3-d4", "e3-f4", "g3-f4", "g3-h4"]);
  assert.ok(api.legalMoves(game).every((move) => move.captures.length === 0));
});

test("a capture is mandatory when a quiet move is also available", () => {
  const game = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "........",
      "...r....",
      "..b.....",
      "........",
      "........"
    ],
    turn: "black"
  });
  const moves = api.legalMoves(game);
  assert.deepEqual(notations(game), ["c3xe5"]);
  assert.equal(moves[0].captures.length, 1);
  const next = api.applyMove(game, moves[0]);
  assert.equal(next.board[api.parseSquare("e5").r][api.parseSquare("e5").c], "b");
  assert.equal(next.board[api.parseSquare("d4").r][api.parseSquare("d4").c], null);
  assert.equal(next.board[api.parseSquare("c3").r][api.parseSquare("c3").c], null);
  assert.equal(next.result.winner, "black");
  assert.equal(next.result.reason, "no-pieces");
  assert.equal(countPieces(game), 2, "applying a move must leave the previous board alone");
});

test("a multi-jump is one move and removes every captured piece", () => {
  const game = api.createGame({
    board: [
      "........",
      "r.......",
      ".....r..",
      "........",
      "...r....",
      "..b.....",
      "........",
      "........"
    ],
    turn: "black"
  });
  const moves = api.legalMoves(game);
  assert.deepEqual(notations(game), ["c3xe5xg7"]);
  assert.equal(moves[0].captures.length, 2);
  assert.equal(moves[0].promote, false);
  const next = api.applyMove(game, moves[0]);
  assert.equal(next.board[api.parseSquare("g7").r][api.parseSquare("g7").c], "b");
  assert.equal(next.board[api.parseSquare("f6").r][api.parseSquare("f6").c], null);
  assert.equal(next.board[api.parseSquare("d4").r][api.parseSquare("d4").c], null);
  assert.equal(next.board[api.parseSquare("a7").r][api.parseSquare("a7").c], "r");
  assert.equal(next.turn, "red");
  assert.equal(next.result, null);
  assert.equal(next.noProgress, 0);
  assert.equal(next.captures.black, 2);
});

test("the longest capture is not required", () => {
  const game = api.createGame({
    board: [
      "........",
      "........",
      ".....r..",
      "........",
      ".r...r..",
      "b.....b.",
      "........",
      "........"
    ],
    turn: "black"
  });
  const moves = api.legalMoves(game);
  assert.deepEqual(notations(game), ["a3xc5", "g3xe5xg7"]);
  const shortMove = moves.find((move) => move.notation === "a3xc5");
  const longMove = moves.find((move) => move.notation === "g3xe5xg7");
  assert.equal(shortMove.captures.length, 1);
  assert.equal(longMove.captures.length, 2);
  assert.equal(moves.some((move) => move.notation === "g3xe5"), false);
});

test("a man crowns on a quiet move into the king row and the quiet counter resets", () => {
  const game = api.createGame({
    board: [
      "........",
      "..b.....",
      "........",
      "........",
      "........",
      "r.......",
      "........",
      "........"
    ],
    turn: "black",
    noProgress: 4
  });
  const move = api.legalMoves(game).find((item) => item.notation === "c7-d8");
  assert.ok(move);
  assert.equal(move.promote, true);
  const next = api.applyMove(game, move);
  assert.equal(next.board[api.parseSquare("d8").r][api.parseSquare("d8").c], "B");
  assert.equal(next.kingsMade.black, 1);
  assert.equal(next.noProgress, 0);
  assert.equal(next.turn, "red");
  assert.equal(next.result, null);
});

test("kinging ends a capture chain even when the new king could jump again", () => {
  const game = api.createGame({
    board: [
      "........",
      "..r.r...",
      ".b......",
      "........",
      "........",
      "........",
      "........",
      "........"
    ],
    turn: "black"
  });
  const moves = api.legalMoves(game);
  assert.deepEqual(notations(game), ["b6xd8"]);
  assert.equal(moves[0].promote, true);
  assert.equal(moves[0].captures.length, 1);
  const next = api.applyMove(game, moves[0]);
  assert.equal(next.board[api.parseSquare("d8").r][api.parseSquare("d8").c], "B");
  assert.equal(next.board[api.parseSquare("e7").r][api.parseSquare("e7").c], "r");
  assert.equal(next.board[api.parseSquare("c7").r][api.parseSquare("c7").c], null);
  assert.equal(next.board[api.parseSquare("f6").r][api.parseSquare("f6").c], null);
  assert.equal(next.turn, "red");
});

test("men move only forward and kings move and capture backward", () => {
  const blackMan = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "....b...",
      "...r....",
      "........",
      "........",
      "........"
    ],
    turn: "black"
  });
  assert.deepEqual(notations(blackMan), ["e5-d6", "e5-f6"]);

  const redMan = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "........",
      "...r....",
      "........",
      "........",
      "b......."
    ],
    turn: "red"
  });
  assert.deepEqual(notations(redMan), ["d4-c3", "d4-e3"]);

  const king = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "....B...",
      "........",
      "........",
      "........",
      "r......."
    ],
    turn: "black"
  });
  assert.deepEqual(notations(king), ["e5-d4", "e5-d6", "e5-f4", "e5-f6"]);

  const kingCapture = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "....B...",
      "...r....",
      "........",
      "........",
      "........"
    ],
    turn: "black"
  });
  const jumps = api.legalMoves(kingCapture);
  assert.deepEqual(notations(kingCapture), ["e5xc3"]);
  const after = api.applyMove(kingCapture, jumps[0]);
  assert.equal(after.board[api.parseSquare("c3").r][api.parseSquare("c3").c], "B");
  assert.equal(after.kingsMade.black, 0);
  assert.equal(after.result.winner, "black");
  assert.equal(after.result.reason, "no-pieces");
});

test("the side to move loses with no pieces or with no legal move", () => {
  const bare = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "........",
      "........",
      "r.......",
      "........",
      "........"
    ],
    turn: "black"
  });
  assert.equal(bare.result.type, "win");
  assert.equal(bare.result.winner, "red");
  assert.equal(bare.result.reason, "no-pieces");

  const blocked = api.createGame({
    board: [
      ".r......",
      "b.......",
      "........",
      "........",
      "........",
      "........",
      "........",
      "........"
    ],
    turn: "black"
  });
  assert.equal(blocked.result.type, "win");
  assert.equal(blocked.result.winner, "red");
  assert.equal(blocked.result.reason, "no-moves");
  assert.equal(api.legalMoves(blocked).length, 0);
});

test("two quiet plies at the no-progress limit draw the game", () => {
  let game = api.createGame({
    board: [
      ".......B",
      "........",
      "........",
      "........",
      "........",
      "r.......",
      "........",
      "........"
    ],
    turn: "black",
    noProgressLimit: 2,
    maxPlies: 20
  });
  assert.equal(game.result, null);
  const first = api.legalMoves(game);
  assert.deepEqual(notations(game), ["h8-g7"]);
  game = api.applyMove(game, first[0]);
  assert.equal(game.result, null);
  assert.equal(game.noProgress, 1);
  const second = api.legalMoves(game);
  assert.ok(second.length > 0);
  assert.ok(second.every((move) => move.captures.length === 0));
  game = api.applyMove(game, second[0]);
  assert.equal(game.result.type, "draw");
  assert.equal(game.result.reason, "no-progress");
  assert.equal(game.ply, 2);
});

test("headless matches finish for several seeds and obey the rules", () => {
  const seeds = ["checkers-01", "alpha", "bravo", "night-seed", "draughts-7", "msp-42"];
  const summaries = [];
  for (const seed of seeds) {
    const summary = api.playGame({
      seed,
      depth: 2,
      noProgressLimit: 40,
      maxPlies: 160,
      blackStrategy: "positional",
      redStrategy: "positional"
    });
    assert.ok(summary.result === "win" || summary.result === "draw", seed);
    assert.ok(summary.plies >= 1, seed);
    assert.equal(summary.history.length, summary.plies, seed);
    assert.equal(summary.remaining.black + summary.captures.red, 12, seed);
    assert.equal(summary.remaining.red + summary.captures.black, 12, seed);
    assert.match(summary.transcript, /Result:/);
    assert.match(summary.transcript, /h g f e d c b a/);
    replay(summary);
    summaries.push(summary);
    console.log(`${seed}\t${summary.title}\t${summary.reason}\tplies ${summary.plies}\tcaptures ${summary.captures.black + summary.captures.red}`);
  }

  const again = api.playGame({
    seed: "checkers-01",
    depth: 2,
    noProgressLimit: 40,
    maxPlies: 160
  });
  assert.deepEqual(Array.from(again.history), Array.from(summaries[0].history));

  const viaMatch = api.createMatch({
    seed: "alpha",
    depth: 2,
    noProgressLimit: 40,
    maxPlies: 160
  }).playAll();
  assert.deepEqual(Array.from(viaMatch.history), Array.from(summaries[1].history));

  const randomStarts = ["s1", "s2", "s3", "s4", "s5", "s6", "s7", "s8"].map((seed) => {
    return api.playGame({
      seed,
      blackStrategy: "random",
      redStrategy: "random",
      depth: 1,
      noProgressLimit: 30,
      maxPlies: 80
    }).history[0];
  });
  assert.ok(new Set(randomStarts).size > 1, "different seeds should not all open with the same move");
  for (const seed of ["s1", "s2", "s3"]) {
    const summary = api.playGame({
      seed,
      blackStrategy: "random",
      redStrategy: "material",
      depth: 2,
      noProgressLimit: 36,
      maxPlies: 100
    });
    assert.ok(summary.result === "win" || summary.result === "draw");
    replay(summary);
  }
});

test("human moves reject illegal squares and enforce a forced capture", () => {
  const opening = api.beginHumanState(api.createGame());
  const illegal = api.attemptHumanMove(opening, "c3", "c4");
  assert.equal(illegal.ok, false);
  assert.equal(illegal.reason, "illegal");
  assert.equal(illegal.handedOff, false);
  assert.equal(illegal.state.game, opening.game);
  assert.equal(opening.game.ply, 0);

  const forced = api.beginHumanState(api.createGame({
    board: [
      "........",
      "........",
      "........",
      "........",
      "...r....",
      "b.b.....",
      "........",
      "........"
    ],
    turn: "black"
  }));
  const quiet = api.attemptHumanMove(forced, "c3", "b4");
  assert.equal(quiet.ok, false);
  assert.equal(quiet.reason, "forced-capture");
  assert.equal(forced.game.board[api.parseSquare("d4").r][api.parseSquare("d4").c], "r");
  const bystander = api.attemptHumanMove(forced, "a3", "b4");
  assert.equal(bystander.ok, false);
  assert.equal(bystander.reason, "forced-capture");
  const capture = api.attemptHumanMove(forced, "c3", "e5");
  assert.equal(capture.ok, true);
  assert.equal(capture.reason, "complete");
  assert.equal(capture.handedOff, true);
  assert.equal(capture.move.notation, "c3xe5");
  assert.equal(capture.state.game.turn, "red");
  assert.equal(capture.state.pending, null);
});

test("a human multi-jump continues with the same piece, and kinging ends the turn", () => {
  let state = api.beginHumanState(api.createGame({
    board: [
      "........",
      "r.......",
      ".....r..",
      "........",
      "...r....",
      "..b.....",
      "........",
      "........"
    ],
    turn: "black"
  }));
  const partial = api.attemptHumanMove(state, "c3", "e5");
  assert.equal(partial.ok, true);
  assert.equal(partial.reason, "continue");
  assert.equal(partial.handedOff, false);
  assert.equal(partial.state.game.turn, "black");
  assert.equal(partial.state.game.ply, 0);
  assert.equal(partial.state.pending.step, 1);
  assert.deepEqual(
    Array.from(api.landingChoices(partial.state, api.parseSquare("e5")), (sq) => api.squareName(sq.r, sq.c)),
    ["g7"]
  );
  const abandoned = api.attemptHumanMove(partial.state, "a7", "b6");
  assert.equal(abandoned.ok, false);
  assert.equal(abandoned.reason, "must-continue");
  assert.equal(abandoned.state, partial.state);
  const finished = api.attemptHumanMove(partial.state, "e5", "g7");
  assert.equal(finished.ok, true);
  assert.equal(finished.reason, "complete");
  assert.equal(finished.handedOff, true);
  assert.equal(finished.move.notation, "c3xe5xg7");
  assert.equal(finished.state.game.turn, "red");
  assert.equal(finished.state.game.board[api.parseSquare("g7").r][api.parseSquare("g7").c], "b");
  assert.equal(finished.state.game.board[api.parseSquare("d4").r][api.parseSquare("d4").c], null);
  assert.equal(finished.state.game.board[api.parseSquare("f6").r][api.parseSquare("f6").c], null);
  assert.equal(finished.state.game.board[api.parseSquare("a7").r][api.parseSquare("a7").c], "r");

  const crowning = api.beginHumanState(api.createGame({
    board: [
      "........",
      "..r.r...",
      ".b......",
      "........",
      "........",
      "........",
      "........",
      "........"
    ],
    turn: "black"
  }));
  const crowned = api.attemptHumanMove(crowning, "b6", "d8");
  assert.equal(crowned.reason, "complete");
  assert.equal(crowned.handedOff, true);
  assert.equal(crowned.state.pending, null);
  assert.equal(crowned.state.game.turn, "red");
  assert.equal(crowned.state.game.board[api.parseSquare("d8").r][api.parseSquare("d8").c], "B");
  assert.equal(crowned.state.game.board[api.parseSquare("e7").r][api.parseSquare("e7").c], "r");
});

test("a completed human move hands the turn to the computer reply", () => {
  const state = api.beginHumanState(api.createGame({ seed: "handoff", depth: 2 }));
  assert.equal(api.isHumanTurn("human-black", "black"), true);
  assert.equal(api.isHumanTurn("human-black", "red"), false);
  assert.equal(api.isHumanTurn("computer", "black"), false);
  assert.equal(api.normalizeMode("black"), "human-black");
  const human = api.attemptHumanMove(state, "c3", "d4");
  assert.equal(human.ok, true);
  assert.equal(human.handedOff, true);
  assert.equal(human.state.game.turn, "red");
  assert.equal(human.move.notation, "c3-d4");
  const reply = api.computerReply(human.state, {
    seed: "handoff",
    depth: 2,
    blackStrategy: "positional",
    redStrategy: "positional"
  });
  assert.equal(reply.ok, true);
  assert.equal(reply.handedOff, true);
  assert.equal(reply.state.game.turn, "black");
  assert.equal(reply.state.game.ply, 2);
  assert.equal(reply.state.pending, null);
  const again = api.computerReply(human.state, {
    seed: "handoff",
    depth: 2,
    blackStrategy: "positional",
    redStrategy: "positional"
  });
  assert.equal(again.move.notation, reply.move.notation);
  assert.ok(html.includes('id="play-mode"'));
  assert.ok(html.includes('id="undo"'));
  assert.ok(html.includes("Human vs human"));
  const readme = fs.readFileSync(readmePath, "utf8");
  assert.match(readme, /Play Red, Black, or both sides/);
});

test("the stronger engine finds a winning multi-jump and refuses a one-move hang", () => {
  const winning = api.createGame({
    board: [
      "........",
      "........",
      ".....r..",
      "..B.....",
      "...r....",
      "..b.....",
      "........",
      "........"
    ],
    turn: "black"
  });
  const jump = api.chooseEngineMove(winning, {
    strategy: "positional",
    depth: 4,
    nodes: 20000,
    quiescence: true,
    seed: "tactic"
  });
  assert.equal(jump.notation, "c3xe5xg7");
  assert.equal(winning.ply, 0);

  const hanging = api.createGame({
    board: [
      "........",
      "........",
      "........",
      "....r...",
      "........",
      "..b.....",
      "........",
      "B......."
    ],
    turn: "black"
  });
  const safe = api.chooseEngineMove(hanging, {
    strategy: "positional",
    depth: 4,
    nodes: 16000,
    quiescence: true,
    seed: "safe"
  });
  assert.notEqual(safe.notation, "c3-d4");
  const again = api.chooseEngineMove(hanging, {
    strategy: "positional",
    depth: 4,
    nodes: 16000,
    quiescence: true,
    seed: "safe"
  });
  assert.equal(again.notation, safe.notation);

  const hinted = api.hintMove(api.createGame(), {
    strategy: "positional",
    depth: 3,
    nodes: 8000,
    quiescence: true,
    seed: "hint"
  });
  assert.ok(hinted);
  assert.ok(api.legalMoves(api.createGame()).some((move) => move.notation === hinted.notation));
  assert.ok(html.includes('id="difficulty"'));
  assert.ok(html.includes('id="hint"'));
  assert.ok(html.includes('id="black-captured"'));
  assert.ok(html.includes('id="red-captured"'));
});

test("Expert beats the old depth-2 positional engine", { timeout: 120000 }, () => {
  const seeds = ["s1", "s2", "s3", "s4", "s5", "s6", "s7", "s8", "s9", "s10", "s11", "s12"];
  let wins = 0;
  let draws = 0;
  let losses = 0;
  const lines = [];
  for (let i = 0; i < seeds.length; i++) {
    const expertBlack = i % 2 === 0;
    const seed = seeds[i];
    let game = api.createGame({ noProgressLimit: 70, maxPlies: 160, seed, firstPlayer: "black" });
    while (!game.result) {
      const expertTurn = expertBlack ? game.turn === "black" : game.turn === "red";
      const move = expertTurn
        ? api.chooseEngineMove(game, { strategy: "positional", depth: 7, nodes: 100000, quiescence: true, seed })
        : api.chooseMoveLegacy(game, "positional", 2, api.createRng(seed + "|legacy|" + game.ply));
      assert.ok(move, seed);
      game = api.applyMove(game, move);
    }
    const expertSide = expertBlack ? "black" : "red";
    let outcome = "draw";
    if (game.result.type === "win" && game.result.winner === expertSide) {
      wins += 1;
      outcome = "win";
    } else if (game.result.type === "win") {
      losses += 1;
      outcome = "loss";
    } else {
      draws += 1;
    }
    lines.push(seed + " " + outcome + " " + game.result.reason + " plies " + game.ply);
  }
  console.log(lines.join("\n"));
  console.log("Expert vs depth-2 positional: " + wins + " wins, " + draws + " draws, " + losses + " losses");
  assert.equal(wins + draws + losses, seeds.length);
  assert.ok(wins >= 7, "Expert should win a clear majority");
  assert.ok(wins > losses, "Expert should beat the old engine");
});

test("a deeper seeded match also runs to a result", () => {
  const summary = api.playGame({ seed: "checkers-01", depth: 3, noProgressLimit: 50, maxPlies: 180 });
  assert.ok(summary.result === "win" || summary.result === "draw");
  assert.equal(summary.history.length, summary.plies);
  replay(summary);
  console.log(`checkers-01 depth 3\t${summary.title}\t${summary.reason}\tplies ${summary.plies}`);
});

test("engine avoids a threefold repetition draw when ahead in material", () => {
  const game = api.createGame({
    board: [
      "...B....",
      "........",
      ".B...R..",
      "........",
      "...B....",
      "........",
      "........",
      "........"
    ],
    turn: "black"
  });
  const candidates = api.legalMoves(game);
  assert.ok(candidates.length >= 2);
  const trapMove = api.chooseEngineMove(game, { strategy: "positional", depth: 4, nodes: 16000, quiescence: true, seed: "rep" });
  const trapAfter = api.applyMove(game, trapMove);
  const trapKey = "red|" + trapAfter.board.map((row) => row.map((c) => c || ".").join("")).join("/");
  game.repetition[trapKey] = 2;
  const avoided = api.chooseEngineMove(game, { strategy: "positional", depth: 4, nodes: 16000, quiescence: true, seed: "rep" });
  assert.notEqual(avoided.notation, trapMove.notation, "winning side avoids walking into a 3rd repetition");
});

test("scenarios, position evaluation, and series benchmark obey rules and determinism", () => {
  const openingEval = api.evaluatePosition(api.createGame());
  assert.equal(openingEval.score, 0);
  assert.equal(openingEval.blackPct, 50);
  for (const [name, spec] of Object.entries(api.SCENARIOS)) {
    const game = api.createGame({ board: spec.board, firstPlayer: spec.firstPlayer });
    assertDarkSquaresAndCrowning(game);
    assert.ok(api.legalMoves(game).length > 0, name + " has legal moves");
  }
  const seriesA = api.runSeries({ seed: "lab", games: 4, depth: 2, noProgressLimit: 36, maxPlies: 100 });
  const seriesB = api.runSeries({ seed: "lab", games: 4, depth: 2, noProgressLimit: 36, maxPlies: 100 });
  assert.equal(seriesA.games, 4);
  assert.equal(seriesA.blackWins + seriesA.redWins + seriesA.draws, 4);
  assert.equal(seriesA.results[0].firstPlayer, "black");
  assert.equal(seriesA.results[1].firstPlayer, "red");
  assert.deepEqual(
    seriesA.results.map((r) => r.history),
    seriesB.results.map((r) => r.history)
  );
});

test("LLM prompt stays compact with explicit piece coordinates and custom endpoints allow local keyless servers", async () => {
  let game = api.createGame();
  const history = [];
  for (let i = 0; i < 16; i++) {
    const move = api.legalMoves(game)[0];
    history.push(move);
    game = api.applyMove(game, move);
  }
  const prompt = api.buildLLMPrompt(game, history);
  assert.match(prompt, /Black pieces: men \[/);
  assert.match(prompt, /Red pieces: men \[/);
  assert.ok(prompt.length < 2200, "late-game prompt stays compact without raw repetition board dumps");

  let seenAuth = "unset";
  let seenMeta = null;
  const move = await api.requestLLMMove(
    game,
    { provider: "custom", model: "qwen2.5:7b", endpoint: "http://127.0.0.1:11434/v1/chat/completions", apiKey: "" },
    prompt,
    undefined,
    (_text, meta) => { seenMeta = meta; },
    async (url, options) => {
      assert.equal(url, "http://127.0.0.1:11434/v1/chat/completions");
      seenAuth = options.headers.Authorization;
      const choice = api.legalMoves(game)[0].notation;
      return {
        ok: true,
        json: async () => ({
          choices: [{ message: { content: JSON.stringify({ move: choice }) } }],
          usage: { prompt_tokens: 240, completion_tokens: 8 }
        })
      };
    }
  );
  assert.equal(seenAuth, undefined);
  assert.equal(move.notation, api.legalMoves(game)[0].notation);
  assert.equal(seenMeta.usage.inputTokens, 240);
  assert.equal(seenMeta.usage.outputTokens, 8);
});

test("timeline scrubbing, Play from here branching, board flip, and side swap work cleanly", () => {
  const { get } = loadPage("computer", async () => { throw new Error("unexpected network"); });
  get("step").emit("click");
  assert.equal(get("board-overlay").children.some((el) => el.tag === "polygon"), true, "move overlay includes a directional arrowhead");
  get("step").emit("click");
  get("step").emit("click");
  assert.equal(get("move-counter").textContent, "3");
  assert.equal(get("move-log").children.length, 3);

  get("scrub-first").emit("click");
  assert.equal(get("move-counter").textContent, "0");
  assert.equal(get("branch-here").hidden, false);

  get("scrub-next").emit("click");
  assert.equal(get("move-counter").textContent, "1");

  get("branch-here").emit("click");
  assert.equal(get("branch-here").hidden, true);
  assert.equal(get("move-counter").textContent, "1");
  assert.equal(get("move-log").children.length, 1);

  assert.equal(get("file-labels").children[0].textContent, "h");
  get("flip-board").emit("click");
  assert.equal(get("file-labels").children[0].textContent, "a");

  get("black-controller").value = "llm";
  get("black-provider").value = "gemini";
  get("black-model").value = "gemini-2.5-flash";
  get("black-apiKey").value = "dummy-swap-key";
  get("swap-computers").emit("click");
  assert.equal(get("red-controller").value, "llm");
  assert.equal(get("red-provider").value, "gemini");
  assert.equal(get("red-model").value, "gemini-2.5-flash");
  assert.equal(get("red-apiKey").value, "dummy-swap-key");
  assert.equal(get("black-controller").value, "engine");

  const presetMatches = [...html.matchAll(/<button[^>]*data-preset="([^"]+)"[^>]*>([\s\S]*?)<\/button>/g)];
  assert.equal(presetMatches.length, Object.keys(api.PRESETS).length);
  for (const [, key, inner] of presetMatches) {
    assert.match(inner, /class="preset-desc"/, key + " preset includes a visible description");
  }
  assert.ok(html.includes('id="replay-desc"'));
  assert.ok(html.includes('id="new-seed-desc"'));

  get("red-controller").value = "engine";
  get("max-plies").value = "2";
  get("settings").emit("submit");
  get("step").emit("click");
  get("step").emit("click");
  assert.equal(get("new-game").hidden, false, "New game button appears at top when a computer match ends");
  const finishedSeed = get("seed").value;
  get("new-game").emit("click");
  assert.equal(get("move-counter").textContent, "0");
  assert.notEqual(get("seed").value, finishedSeed, "New game in engine-vs-engine rolls a fresh seed distinct from Watch again");
});

test("LLM parameters export and import cleanly via local JSON files without auto-sending billable requests", async () => {
  let networkCalls = 0;
  const pageA = loadPage("human-black", async () => {
    networkCalls += 1;
    throw new Error("unexpected network call during export/import");
  });
  pageA.get("red-controller").value = "llm";
  pageA.get("red-controller").emit("change");
  pageA.get("red-provider").value = "anthropic";
  pageA.get("red-provider").emit("change");
  pageA.get("red-model").value = "claude-sonnet-4-6";
  pageA.get("red-apiKey").value = "sk-ant-test-not-real";
  pageA.get("black-strategy").value = "material";

  pageA.get("export-llm-config").emit("click");
  assert.equal(pageA.downloads.length, 1);
  assert.equal(pageA.downloads[0].filename, "checkers-llm-config.json");
  const fullWithKeysText = await pageA.downloads[0].blob.text();
  const fullWithKeys = JSON.parse(fullWithKeysText);
  assert.equal(fullWithKeys.schema, api.LLM_CONFIG_SCHEMA);
  assert.equal(fullWithKeys.playMode, "human-black");
  assert.equal(fullWithKeys.players.red.controller, "llm");
  assert.equal(fullWithKeys.players.red.provider, "anthropic");
  assert.equal(fullWithKeys.players.red.model, "claude-sonnet-4-6");
  assert.equal(fullWithKeys.players.red.apiKey, "sk-ant-test-not-real");

  pageA.get("llm-include-keys").checked = false;
  pageA.get("red-export-llm").emit("click");
  assert.equal(pageA.downloads.length, 2);
  assert.equal(pageA.downloads[1].filename, "checkers-llm-red-anthropic.json");
  const redWithoutKeysText = await pageA.downloads[1].blob.text();
  const redWithoutKeys = JSON.parse(redWithoutKeysText);
  assert.equal(redWithoutKeys.schema, api.LLM_SIDE_SCHEMA);
  assert.equal("apiKey" in redWithoutKeys, false, "unchecked key toggle omits API keys from exported file");

  const pageB = loadPage("computer", async () => {
    networkCalls += 1;
    throw new Error("importing JSON must not trigger API requests");
  });
  pageB.get("llm-config-file").files = [{ name: "saved-llm.json", text: async () => fullWithKeysText }];
  pageB.get("llm-config-file").emit("change");
  await new Promise(setImmediate);

  assert.equal(networkCalls, 0, "importing LLM JSON never fires unsolicited network requests");
  assert.equal(pageB.get("play-mode").value, "human-black");
  assert.equal(pageB.get("red-controller").value, "llm");
  assert.equal(pageB.get("red-provider").value, "anthropic");
  assert.equal(pageB.get("red-model").value, "claude-sonnet-4-6");
  assert.equal(pageB.get("red-apiKey").value, "sk-ant-test-not-real");
  assert.equal(pageB.get("black-strategy").value, "material");
  assert.equal(pageB.get("llm-config-status").dataset.state, "verified");
  assert.equal(pageB.get("llm-config-status").textContent.includes("sk-ant-test-not-real"), false);

  pageB.get("red-model").value = "claude-opus-5-5";
  pageB.get("red-llm-file").files = [{ name: "red-no-key.json", text: async () => redWithoutKeysText }];
  pageB.get("red-llm-file").emit("change");
  await new Promise(setImmediate);
  assert.equal(pageB.get("red-model").value, "claude-sonnet-4-6");
  assert.equal(pageB.get("red-apiKey").value, "sk-ant-test-not-real", "importing a key-free profile preserves an existing typed key");

  pageB.get("llm-config-file").files = [{ name: "bad.json", text: async () => "sk-secret-accidental-paste" }];
  pageB.get("llm-config-file").emit("change");
  await new Promise(setImmediate);
  assert.equal(pageB.get("llm-config-status").dataset.state, "failed");
  assert.equal(pageB.get("llm-config-status").textContent.includes("sk-secret-accidental-paste"), false);
  assert.equal(pageB.get("red-provider").value, "anthropic", "failed import leaves prior settings intact");

  for (const bad of [
    "[]",
    '{"provider":"unknown-provider"}',
    '{"provider":"custom","endpoint":"ftp://127.0.0.1"}',
    '{"playMode":"invalid","players":{"black":{"provider":"openai"}}}',
    '{"hello":"world"}'
  ]) {
    assert.throws(() => api.parseLLMConfigJSON(bad));
  }
});

