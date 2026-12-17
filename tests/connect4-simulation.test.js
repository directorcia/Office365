const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const htmlPath = path.join(__dirname, "..", "docs", "connect4-simulation.html");
const indexPath = path.join(__dirname, "..", "docs", "index.html");
const readmePath = path.join(__dirname, "..", "README.md");
const html = fs.readFileSync(htmlPath, "utf8");
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
const simulation = scripts.at(-1)[1];

function loadApi() {
  const sandbox = {
    window: {},
    document: {
      lastModified: "2026-12-17T12:00:00Z",
      getElementById() { return null; }
    },
    URLSearchParams,
    console
  };
  sandbox.window = sandbox.window;
  vm.runInNewContext(simulation, sandbox, { filename: "connect4-simulation.html" });
  assert.ok(sandbox.window.__CONNECT4_SIM__, "rules engine is exported for headless play");
  return sandbox.window.__CONNECT4_SIM__;
}

const api = loadApi();

function loadPage(mode, fetchImpl, search = "") {
  const elements = new Map();
  const downloads = [];
  const blobs = new Map();
  let nextBlobId = 1;
  const listeners = new Map();
  class Element {
    constructor(tag = "div") {
      this.tag = tag;
      this.children = [];
      this.dataset = {};
      this.listeners = new Map();
      this.value = "";
      this.textContent = "";
      this.className = "";
      this.hidden = false;
      this.disabled = false;
      this.checked = false;
    }
    set id(value) { elements.set(value, this); }
    get childElementCount() { return this.children.length; }
    get options() { return this.children; }
    appendChild(child) {
      this.children.push(child);
      if (this.tag === "select" && !this.value && child.value) this.value = child.value;
      return child;
    }
    append(...children) { children.forEach((child) => this.appendChild(child)); }
    prepend(child) { this.children.unshift(child); }
    replaceChildren(...children) { this.children = children; }
    setAttribute() {}
    querySelector() { return null; }
    click() {
      if (this.tag === "a" && this.download) downloads.push({ filename: this.download, blob: blobs.get(this.href) });
      this.emit("click");
    }
    reportValidity() { return this.disabled || !this.required || Boolean(this.value); }
    addEventListener(name, callback) {
      if (!this.listeners.has(name)) this.listeners.set(name, []);
      this.listeners.get(name).push(callback);
    }
    emit(name, event) {
      const payload = event || { preventDefault() {}, key: "" };
      if (!payload.preventDefault) payload.preventDefault = () => {};
      for (const callback of this.listeners.get(name) || []) callback(payload);
    }
  }
  for (const match of html.matchAll(/<([a-z][\w-]*)\b[^>]*\bid="([^"]+)"[^>]*>/gi)) {
    const element = new Element(match[1]);
    element.id = match[2];
  }
  const values = {
    "play-mode": mode,
    difficulty: "expert",
    seed: "verification-test",
    "sim-speed": "600",
    "red-controller": "engine",
    "yellow-controller": "engine"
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
  const documentListeners = new Map();
  const sandbox = {
    window: { location: { search }, Blob, URL: mockURL },
    document: {
      lastModified: "2026-12-17T12:00:00Z",
      getElementById: (id) => elements.get(id),
      createElement: (tag) => new Element(tag),
      addEventListener(name, callback) {
        if (!documentListeners.has(name)) documentListeners.set(name, []);
        documentListeners.get(name).push(callback);
      },
      querySelectorAll: () => []
    },
    Blob, URL: mockURL, URLSearchParams, AbortController, console,
    fetch: fetchImpl,
    setTimeout(callback, delay) { const id = nextTimer++; timers.set(id, { callback, delay }); return id; },
    clearTimeout(id) { timers.delete(id); }
  };
  sandbox.window = sandbox.window;
  vm.runInNewContext(simulation, sandbox, { filename: "connect4-simulation.html" });
  return {
    get: (id) => elements.get(id),
    timers,
    downloads,
    listeners,
    key(event) {
      for (const callback of documentListeners.get("keydown") || []) callback(event);
    }
  };
}

function cells(list) {
  return Array.from(list, (cell) => cell.row + "," + cell.col).sort().join("|");
}

function same(actual, expected) {
  assert.equal(JSON.stringify(actual), JSON.stringify(expected));
}

function replay(moves) {
  let game = api.createGame();
  const before = [];
  for (const notation of moves) {
    before.push(api.formatBoard(game.board));
    const next = api.applyMove(game, notation);
    assert.equal(api.formatBoard(game.board), before.at(-1), "applyMove mutated the prior board");
    game = next;
  }
  return game;
}

test("the simulation script parses and follows the docs theme", () => {
  assert.equal(scripts.length >= 2, true);
  assert.ok(new vm.Script(simulation, { filename: "connect4-simulation.html" }));
  assert.equal(api.RULESET, "connect4-7x6");
  assert.equal(api.COLS, 7);
  assert.equal(api.ROWS, 6);
  assert.ok(html.includes('new URLSearchParams(window.location.search).get("scoutTheme")'));
  assert.ok(html.includes('html[data-theme="dark"]'));
  assert.ok(html.includes("--cp-accent: #b11f4b;"));
  assert.ok(html.includes("--cp-accent: #fd8ea1;"));
  assert.ok(html.includes('id="move-counter"'));
  assert.ok(html.includes('id="seed"'));
  assert.ok(html.includes('id="sim-speed"'));
  assert.ok(html.includes('type="range"'));
  assert.ok(html.includes("no Microsoft 365 tenant"));
  assert.equal(html.includes("localStorage"), false);
  assert.equal(/<script[^>]+src=/.test(html), false);
  assert.equal(/XMLHttpRequest|WebSocket|EventSource/.test(html), false);
  assert.equal(/graph\.microsoft|login\.microsoftonline|Invoke-WebRequest|Invoke-RestMethod|Connect-MgGraph/i.test(html), false);

  const styleMatch = html.match(/<style>([\s\S]*?)<\/style>/);
  assert.ok(styleMatch, "style block exists");
  const withoutThemeVars = styleMatch[1]
    .replace(/:root\s*\{[\s\S]*?\}/, "")
    .replace(/html\[data-theme="dark"\]\s*\{[\s\S]*?\}/, "");
  assert.equal(/#[0-9a-fA-F]{3,8}\b/.test(withoutThemeVars), false, "No hardcoded hex colors in component CSS");
  assert.equal(/\b(?:rgb|hsl)a?\(/.test(withoutThemeVars), false, "No hardcoded rgb/hsl colors in component CSS");
  assert.match(styleMatch[1], /@keyframes c4-drop/);
  assert.match(styleMatch[1], /\.column:hover/);
  assert.match(styleMatch[1], /\.cell\.win/);
});

test("gravity drops to the lowest cell and a full column is rejected", () => {
  let game = api.createGame();
  assert.equal(game.turn, "red");
  assert.equal(game.ply, 0);
  assert.equal(game.result, null);
  assert.equal(Array.from(api.legalMoves(game), (move) => move.notation).join(","), "1,2,3,4,5,6,7");
  game = api.applyMove(game, "4");
  assert.equal(game.board[5][3], "R");
  assert.equal(game.lastMove.row, 5);
  assert.equal(game.lastMove.notation, "4");
  assert.equal(game.turn, "yellow");
  game = api.applyMove(game, { col: 3 });
  assert.equal(game.board[4][3], "Y");
  game = api.applyMove(game, "column 4");
  assert.equal(game.board[3][3], "R");
  assert.equal(api.countDiscs(game.board).red, 2);
  assert.equal(api.countDiscs(game.board).yellow, 1);

  let column = api.createGame();
  for (let i = 0; i < 6; i++) column = api.applyMove(column, "1");
  assert.equal(api.columnFull(column, 0), true);
  assert.equal(api.canDrop(column, 0), false);
  assert.equal(api.legalMoves(column).some((move) => move.notation === "1"), false);
  const frozen = api.formatBoard(column.board);
  assert.throws(() => api.applyMove(column, "1"), /full/);
  assert.equal(api.formatBoard(column.board), frozen);
  assert.equal(column.ply, 6);
});

test("horizontal, vertical, and both diagonal wins return the winning cells", () => {
  const horizontal = replay(["1", "1", "2", "2", "3", "3", "4"]);
  assert.equal(horizontal.result.type, "win");
  assert.equal(horizontal.result.winner, "red");
  assert.equal(horizontal.result.reason, "connect-four");
  assert.equal(cells(horizontal.result.cells), "5,0|5,1|5,2|5,3");

  const vertical = replay(["1", "2", "1", "2", "1", "2", "1"]);
  assert.equal(vertical.result.winner, "red");
  assert.equal(cells(vertical.result.cells), "2,0|3,0|4,0|5,0");

  const rising = api.createGame({
    board: [".......", ".......", "...R...", "..RY...", ".RYY...", "RYYY..."]
  });
  assert.equal(rising.result.winner, "red");
  assert.equal(cells(rising.result.cells), "2,3|3,2|4,1|5,0");

  const falling = api.createGame({
    board: [".......", ".......", "R......", "YR.....", "YYR....", "YYYR..."]
  });
  assert.equal(falling.result.winner, "red");
  assert.equal(cells(falling.result.cells), "2,0|3,1|4,2|5,3");
  assert.throws(() => api.applyMove(falling, "4"), /over/);
});

test("a full board with no four-in-a-row is a draw", () => {
  const line = ["3", "6", "2", "5", "7", "6", "5", "7", "1", "4", "4", "5", "1", "7", "6", "4", "4", "4", "5", "6", "1", "1", "7", "7", "3", "2", "5", "1", "2", "6", "2", "5", "2", "2", "7", "6", "3", "3", "3", "4", "3", "1"];
  let game = api.createGame();
  for (let i = 0; i < line.length; i++) {
    assert.equal(game.result, null, "ended early at ply " + i);
    game = api.applyMove(game, line[i]);
  }
  assert.equal(game.ply, 42);
  assert.equal(game.result.type, "draw");
  assert.equal(game.result.reason, "full-board");
  assert.equal(game.result.winner, null);
  assert.equal(game.result.cells.length, 0);
  assert.equal(api.legalMoves(game).length, 0);
});

test("bitboard wins agree with the grid rules", () => {
  const rng = api.createRng("agree");
  for (let n = 0; n < 20; n++) {
    let game = api.createGame();
    while (!game.result) {
      assert.equal(api.winsAgree(game), true);
      const moves = api.legalMoves(game);
      game = api.applyMove(game, moves[Math.floor(rng() * moves.length)]);
    }
    assert.ok(game.result.type === "win" || game.result.type === "draw");
  }
});

test("Expert takes a win, blocks a loss, and refuses the cell under an opponent win", () => {
  const win = api.createGame({ board: [".......", ".......", ".......", ".......", ".......", "RRR...."], turn: "red" });
  const before = api.formatBoard(win.board);
  const winning = api.chooseEngineMove(win, { level: "expert", ms: 1500, nodes: 40000, seed: "win" });
  assert.equal(winning.notation, "4");
  assert.equal(api.formatBoard(win.board), before);
  assert.equal(api.applyMove(win, winning).result.winner, "red");

  const block = api.createGame({ board: [".......", ".......", ".......", ".......", ".......", "YYY...."], turn: "red" });
  const blocking = api.chooseEngineMove(block, { level: "expert", ms: 1500, nodes: 40000, seed: "block" });
  assert.equal(blocking.notation, "4");
  const missed = api.applyMove(block, "1");
  assert.equal(api.legalMoves(missed).some((move) => api.isWinningDrop(missed, move)), true);

  const trap = api.createGame({ board: [".......", ".......", ".......", ".......", "YYY....", "RRY...."], turn: "red" });
  const safe = api.chooseEngineMove(trap, { level: "expert", ms: 1500, nodes: 40000, seed: "trap" });
  assert.notEqual(safe.notation, "4");
  const gifted = api.applyMove(api.applyMove(trap, "4"), "4");
  assert.equal(gifted.result.winner, "yellow");
  const again = api.chooseEngineMove(trap, { level: "expert", ms: 1500, nodes: 40000, seed: "trap" });
  assert.equal(again.notation, safe.notation);
});

test("Expert builds a double threat when that is the winning move", () => {
  const game = api.createGame({
    board: [".......", ".......", "Y......", "R.R....", "YRYY...", "RRYYR.."],
    turn: "red"
  });
  assert.equal(game.result, null);
  const move = api.chooseEngineMove(game, { level: "expert", ms: 2000, nodes: 80000, seed: "fork" });
  assert.equal(move.notation, "2");
  const after = api.applyMove(game, move);
  assert.equal(after.result, null);
  assert.ok(api.threatColumns(after, "red").length >= 2);
  assert.equal(api.threatColumns(after, "yellow").length, 0);
  for (const reply of api.legalMoves(after)) {
    const next = api.applyMove(after, reply);
    assert.equal(next.result, null);
    assert.ok(api.legalMoves(next).some((red) => api.isWinningDrop(next, red)), "yellow " + reply.notation + " escaped the fork");
  }
});

test("Expert decisively beats Beginner across multiple games", { timeout: 120000 }, () => {
  const seeds = ["s1", "s2", "s3", "s4", "s5", "s6", "s7", "s8"];
  let wins = 0;
  let draws = 0;
  let losses = 0;
  for (let i = 0; i < seeds.length; i++) {
    const expertRed = i % 2 === 0;
    const summary = api.playGame({
      seed: seeds[i],
      redLevel: expertRed ? "expert" : "beginner",
      yellowLevel: expertRed ? "beginner" : "expert"
    });
    assert.ok(summary.result, seeds[i] + " did not finish");
    const expertSide = expertRed ? "red" : "yellow";
    if (summary.result.type === "draw") draws += 1;
    else if (summary.result.winner === expertSide) wins += 1;
    else losses += 1;
  }
  console.log("Expert vs Beginner: " + wins + " wins, " + draws + " draws, " + losses + " losses");
  assert.equal(wins + draws + losses, seeds.length);
  assert.ok(wins >= 6, "Expert should win a clear majority");
  assert.ok(wins > losses, "Expert should beat Beginner");
});

test("hint, undo, keyboard commands, and mode/level query parsing", () => {
  const opening = api.createGame();
  const hinted = api.hintMove(opening, { level: "casual", seed: "hint", ms: 40, nodes: 2000 });
  assert.ok(hinted);
  assert.ok(api.legalMoves(opening).some((move) => move.notation === hinted.notation));
  const forced = api.hintMove(api.createGame({
    board: [".......", ".......", ".......", ".......", ".......", "RRR...."],
    turn: "red"
  }), { level: "expert", ms: 500, nodes: 5000 });
  assert.equal(forced.notation, "4");

  assert.equal(api.normalizeMode("yellow"), "human-yellow");
  assert.equal(api.normalizeMode("human-human"), "human");
  assert.equal(api.normalizeMode("cvc"), "computer");
  assert.equal(api.normalizeLevel("hard"), "expert");
  assert.equal(api.normalizeLevel("easy"), "beginner");
  same(api.readQuerySettings("?mode=human-yellow&level=casual"), { mode: "human-yellow", level: "casual" });
  same(api.readQuerySettings("?mode=red&difficulty=strong"), { mode: "human-red", level: "expert" });
  assert.equal(api.isHumanTurn("human-yellow", "yellow"), true);
  assert.equal(api.isHumanTurn("human-yellow", "red"), false);
  same(api.parseKeyCommand("ArrowLeft"), { type: "move", delta: -1 });
  same(api.parseKeyCommand("ArrowRight"), { type: "move", delta: 1 });
  same(api.parseKeyCommand(" "), { type: "drop" });
  same(api.parseKeyCommand("Enter"), { type: "drop" });
  same(api.parseKeyCommand("7"), { type: "drop", column: 7 });
  assert.equal(api.parseKeyCommand("q"), null);

  assert.ok(html.includes('id="play-mode"'));
  assert.ok(html.includes('id="difficulty"'));
  assert.ok(html.includes('id="undo"'));
  assert.ok(html.includes('id="hint"'));
  assert.ok(html.includes('id="thinking"'));
  assert.ok(html.includes("Human vs human"));
  assert.ok(html.includes("Human (Yellow) vs computer"));
  assert.ok(html.includes('value="expert" selected'));
});

test("the page applies mode and level, and undo, hint, and keys play legally", () => {
  const linked = loadPage("computer", async () => { throw new Error("unexpected network"); }, "?mode=human-yellow&level=beginner");
  assert.equal(linked.get("play-mode").value, "human-yellow");
  assert.equal(linked.get("difficulty").value, "beginner");
  assert.equal(linked.get("board").children.length, 7);

  const page = loadPage("human", async () => { throw new Error("unexpected network"); });
  assert.equal(page.get("move-counter").textContent, "0");
  assert.equal(page.get("board").children.length, 7);
  page.get("board").children[3].emit("click");
  assert.equal(page.get("move-counter").textContent, "1");
  assert.equal(page.get("red-count").textContent, "1");
  assert.match(page.get("last-move").textContent, /Red column 4/);
  page.get("undo").emit("click");
  assert.equal(page.get("move-counter").textContent, "0");
  assert.equal(page.get("red-count").textContent, "0");
  assert.equal(page.get("last-move").textContent, "No move yet.");

  page.get("hint").emit("click");
  assert.equal(page.get("move-counter").textContent, "0");
  assert.equal(page.get("board").children.some((column) => String(column.className).includes("hint")), true);

  page.key({ key: "Enter", preventDefault() {} });
  assert.equal(page.get("move-counter").textContent, "1");
  page.key({ key: "1", preventDefault() {}, target: { tagName: "INPUT" } });
  assert.equal(page.get("move-counter").textContent, "1", "typing in a field does not drop a disc");
  page.key({ key: "ArrowLeft", preventDefault() {} });
  page.key({ key: " ", preventDefault() {} });
  assert.equal(page.get("yellow-count").textContent, "1");

  const finish = loadPage("human", async () => { throw new Error("unexpected network"); });
  for (const column of [0, 0, 1, 1, 2, 2, 3]) finish.get("board").children[column].emit("click");
  assert.equal(finish.get("verdict-title").textContent, "Red wins");
  assert.equal(finish.get("red-wins").textContent, "1");
  assert.equal(finish.get("board").children[0].children[5].className.includes("win"), true);
  finish.get("new-game").emit("click");
  assert.equal(finish.get("move-counter").textContent, "0");
  assert.equal(finish.get("red-wins").textContent, "1");
  finish.get("reset").emit("click");
  assert.equal(finish.get("red-wins").textContent, "0");
  assert.equal(finish.get("draw-count").textContent, "0");
});

test("LLM prompts list the board, rules, history, and only legal columns", () => {
  let game = api.createGame();
  game = api.applyMove(game, "4");
  const prompt = api.buildLLMPrompt(game, [{ notation: "4" }]);
  assert.ok(prompt.includes(api.formatBoard(game.board)));
  assert.match(prompt, /Gravity decides the row/);
  assert.match(prompt, /Connect four/);
  assert.match(prompt, /Red moves first/);
  assert.match(prompt, /You are Yellow/);
  assert.match(prompt, /Move history: 4/);
  assert.match(prompt, /Legal columns: 1, 2, 3, 4, 5, 6, 7/);
  assert.match(prompt, /\{"move":"column"\}/);
  assert.equal(api.parseLLMMove(game, '{"move":"3"}').notation, "3");
  assert.equal(api.parseLLMMove(game, 'Reasoning first:\n{"move":"3"}').notation, "3");
  assert.equal(api.parseLLMMove(game, '```json\n{"move":"3"}\n```').notation, "3");
  assert.equal(api.parseLLMMove(game, '{"move":3}').notation, "3");
  assert.equal(api.parseLLMMove(game, "column 3").notation, "3");
  for (const reply of ['{"move":"9"}', '{"move":"0"}', '{"move":', "I choose 3", '{"move":"8"}']) {
    assert.throws(() => api.parseLLMMove(game, reply), /No move was played/);
  }
  assert.equal(game.ply, 1);
});

test("LLM adapters send the prompt, reject illegal columns, and retry an invalid move once", async () => {
  const game = api.createGame();
  const prompt = api.buildLLMPrompt(game);
  for (const provider of Object.keys(api.LLM_PROVIDERS)) {
    const config = { provider, model: api.LLM_PROVIDERS[provider].model, apiKey: "test-key-not-real" };
    const controller = new AbortController();
    let reply;
    const move = await api.requestLLMMove(game, config, prompt, controller.signal, (text) => { reply = text; }, async (url, options) => {
      assert.equal(options.signal, controller.signal);
      assert.equal(options.credentials, "omit");
      assert.equal(options.redirect, "error");
      assert.equal(url.includes(config.apiKey), false);
      const body = JSON.parse(options.body);
      if (provider === "openai") {
        assert.equal(body.max_tokens, undefined);
        assert.equal(body.max_completion_tokens, 4096);
      } else if (provider === "anthropic") {
        assert.equal(body.max_tokens, 8192);
        assert.deepEqual(body.output_config.format.schema.properties.move.enum, ["1", "2", "3", "4", "5", "6", "7"]);
      } else if (provider === "gemini") {
        assert.ok(url.endsWith(encodeURIComponent(config.model) + ":generateContent"));
        assert.equal(body.generationConfig.maxOutputTokens, 8192);
        assert.deepEqual(body.generationConfig.responseJsonSchema.properties.move.enum, ["1", "2", "3", "4", "5", "6", "7"]);
      } else {
        assert.equal(body.max_tokens, 256);
      }
      const sent = provider === "gemini" ? body.contents[0].parts[0].text : body.messages[0].content;
      assert.equal(sent, prompt);
      const text = '{"move":"4"}';
      const data = provider === "anthropic"
        ? { stop_reason: "end_turn", content: [{ type: "text", text }] }
        : provider === "gemini"
          ? { candidates: [{ finishReason: "STOP", content: { parts: [{ thought: true, text: "hidden" }, { text }] } }] }
          : { choices: [{ message: { content: text } }] };
      return { ok: true, json: async () => data };
    });
    assert.equal(reply, '{"move":"4"}');
    assert.equal(move.notation, "4");
    assert.equal(game.ply, 0);
  }

  const config = { provider: "openai", model: "gpt-4.1-mini", apiKey: "sk-test-key-not-real" };
  await assert.rejects(api.requestLLMMove(game, config, prompt, undefined, () => {}, async () => ({
    ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"9"}' } }] })
  })), /legal column/);
  await assert.rejects(api.requestLLMMove(game, config, prompt, undefined, () => {}, async () => ({
    ok: false, status: 401, json: async () => ({ error: { message: "bad key " + config.apiKey, type: "invalid_request_error", code: "invalid_api_key" } })
  })), (error) => {
    assert.match(error.message, /HTTP 401/);
    assert.equal(error.message.includes(config.apiKey), false);
    assert.match(error.message, /\[redacted\]/);
    return true;
  });
  assert.equal(game.ply, 0);

  let calls = 0;
  const retried = await api.retryInvalidLLMMove(game, config, prompt, undefined, () => {}, async () => {
    calls += 1;
    const text = calls === 1 ? '{"move":"9"}' : '{"move":"4"}';
    return { ok: true, json: async () => ({ choices: [{ message: { content: text } }] }) };
  });
  assert.equal(calls, 2);
  assert.equal(retried.notation, "4");
  calls = 0;
  await assert.rejects(api.retryInvalidLLMMove(game, config, prompt, undefined, () => {}, async () => {
    calls += 1;
    return { ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"column 9"}' } }] }) };
  }), /legal column/);
  assert.equal(calls, 2, "an illegal column is retried once and then left unplayed");
  assert.equal(game.ply, 0);
});

test("per-side LLM verification and an illegal reply do not change the board", async () => {
  let calls = 0;
  const page = loadPage("human-red", async (_url, options) => {
    calls += 1;
    const body = JSON.parse(options.body);
    if (calls === 1) {
      assert.match(body.messages[0].content, /You are Yellow/);
      return { ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"9"}' } }] }) };
    }
    return { ok: true, json: async () => ({ choices: [{ message: { content: '{"move":"3"}' } }] }) };
  });
  page.get("yellow-controller").value = "llm";
  page.get("yellow-controller").emit("change");
  page.get("yellow-model").value = "gpt-4.1-mini";
  page.get("yellow-apiKey").value = "dummy-key";
  page.get("sim-speed").value = "0";
  page.get("settings").emit("submit");
  const before = page.get("board-text").textContent;
  page.get("yellow-verify-api").emit("click");
  await new Promise(setImmediate);
  assert.equal(calls, 1);
  assert.equal(page.get("yellow-api-status").dataset.state, "failed");
  assert.match(page.get("yellow-api-status").textContent, /legal column/);
  assert.equal(page.get("board-text").textContent, before);
  assert.equal(page.get("move-counter").textContent, "0");

  calls = 0;
  page.get("board").children[3].emit("click");
  assert.equal(page.get("move-counter").textContent, "1");
  const pending = [...page.timers.values()].find((timer) => timer.delay === 0);
  assert.ok(pending, "computer reply is scheduled without blocking");
  pending.callback();
  await new Promise(setImmediate);
  await new Promise(setImmediate);
  assert.equal(calls, 2, "the illegal column is retried once");
  assert.equal(page.get("move-counter").textContent, "2");
  assert.equal(page.get("yellow-count").textContent, "1");
  assert.match(page.get("last-move").textContent, /Yellow column 3/);
  assert.equal(page.get("retry-llm").hidden, true);
});

test("README and the docs index list Connect 4 next to Checkers", () => {
  const indexHtml = fs.readFileSync(indexPath, "utf8");
  const readme = fs.readFileSync(readmePath, "utf8");
  assert.ok(indexHtml.includes('href="connect4-simulation.html"'));
  assert.ok(indexHtml.includes('path: "connect4-simulation.html"'));
  assert.ok(indexHtml.includes("Connect 4"));
  assert.ok(readme.includes("connect4-simulation.html"));
  assert.ok(readme.includes("Connect 4"));
  assert.match(readme, /Play Red, Black, or both sides/);
});
