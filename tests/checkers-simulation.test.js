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

test("page follows the docs simulator theme and makes no network or tenant calls", () => {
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

  assert.equal(/\bfetch\s*\(/.test(html), false);
  assert.equal(/XMLHttpRequest|WebSocket|EventSource/.test(html), false);
  assert.equal(/graph\.microsoft|login\.microsoftonline|Invoke-WebRequest|Invoke-RestMethod|Connect-MgGraph/i.test(html), false);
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
    assert.match(summary.transcript, /a b c d e f g h/);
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
