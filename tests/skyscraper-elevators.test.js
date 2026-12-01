const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const htmlPath = path.join(__dirname, "..", "docs", "skyscraper-elevators.html");
const indexPath = path.join(__dirname, "..", "docs", "index.html");
const html = fs.readFileSync(htmlPath, "utf8");
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
const simScript = scripts.at(-1)[1];

function createSimHarness() {
  const elements = new Map();
  const noOp = () => {};
  let nextFrame = null;

  function makeElement(id) {
    if (elements.has(id)) return elements.get(id);
    const listeners = {};
    const item = {
      id,
      value: "",
      textContent: "",
      disabled: false,
      width: id === "tower-canvas" ? 960 : 320,
      height: id === "tower-canvas" ? 560 : 150,
      dataset: {},
      style: { setProperty: noOp },
      className: "",
      classList: { add: noOp, remove: noOp, toggle: noOp },
      children: [],
      attributes: {},
      parentElement: { setAttribute: noOp },
      addEventListener(type, fn) { listeners[type] = fn; },
      dispatch(type, ev = {}) { listeners[type]?.({ preventDefault: noOp, ...ev }); },
      setAttribute(name, value) { this.attributes[name] = value; },
      scrollIntoView: noOp,
      reportValidity: () => true,
      replaceChildren(...nodes) { this.children = nodes; },
      append(...nodes) { this.children.push(...nodes); },
      appendChild(node) { this.children.push(node); return node; },
      getBoundingClientRect() { return { left: 0, top: 0, width: this.width, height: this.height }; },
      getContext() {
        return {
          clearRect: noOp, fillRect: noOp, strokeRect: noOp,
          beginPath: noOp, moveTo: noOp, lineTo: noOp, arc: noOp,
          fill: noOp, stroke: noOp, setLineDash: noOp, fillText: noOp,
          save: noOp, restore: noOp, setTransform: noOp
        };
      }
    };
    elements.set(id, item);
    return item;
  }

  // Default form values matching HTML
  makeElement("active-algorithm").value = "demand-weighted";
  makeElement("cfg-floors").value = "20";
  makeElement("cfg-lifts").value = "4";
  makeElement("cfg-capacity").value = "10";
  makeElement("cfg-pattern").value = "balanced";
  makeElement("cfg-rate").value = "48";
  makeElement("cfg-duration").value = "600";
  makeElement("cfg-meetings").value = "3";
  makeElement("cfg-meeting-size").value = "28";
  makeElement("cfg-meeting-floor").value = "0";
  makeElement("cfg-meeting-target").value = "lobby";
  makeElement("cfg-speed").value = "4";
  makeElement("cfg-seed").value = "sky-tower-01";
  makeElement("surge-count").value = "25";
  makeElement("surge-target").value = "lobby";

  const windowObj = {
    devicePixelRatio: 1,
    scrollTo: noOp
  };
  const documentObj = {
    lastModified: "2026-12-01T12:00:00Z",
    documentElement: {},
    getElementById: makeElement,
    querySelectorAll: () => [],
    createElement(tag) {
      const node = makeElement(`${tag}-${Math.random()}`);
      node.tagName = tag.toUpperCase();
      return node;
    },
    createTextNode(text) { return { textContent: text }; }
  };

  vm.runInNewContext(simScript, {
    window: windowObj,
    document: documentObj,
    getComputedStyle: () => ({ getPropertyValue: () => "#555555" }),
    requestAnimationFrame: (cb) => { nextFrame = cb; },
    ResizeObserver: function () { this.observe = noOp; },
    Option: function (text, value) { this.text = text; this.value = value; }
  });

  return {
    api: windowObj.__ELEVATOR_SIM__,
    element: makeElement,
    nextFrame: () => nextFrame
  };
}

test("HTML uses Clawpilot theme detection and CSS variables without hardcoded component colors", () => {
  assert.ok(html.includes('new URLSearchParams(window.location.search).get("scoutTheme")'));
  assert.ok(html.includes('html[data-theme="dark"]'));
  assert.ok(html.includes("--cp-accent: #b11f4b;"));
  assert.ok(html.includes("--cp-accent: #fd8ea1;"));

  // Check component CSS outside :root and html[data-theme="dark"] has no hardcoded hex/rgb/hsl colors
  const styleMatch = html.match(/<style>([\s\S]*?)<\/style>/);
  assert.ok(styleMatch, "style block exists");
  const withoutThemeVars = styleMatch[1]
    .replace(/:root\s*\{[\s\S]*?\}/, "")
    .replace(/html\[data-theme="dark"\]\s*\{[\s\S]*?\}/, "");
  assert.equal(/#[0-9a-fA-F]{3,8}\b/.test(withoutThemeVars), false, "No hardcoded hex colors in component CSS");
  assert.equal(/\b(?:rgb|hsl)a?\(/.test(withoutThemeVars), false, "No hardcoded rgb/hsl colors in component CSS");
});

test("docs/index.html lists skyscraper-elevators.html in its inventory", () => {
  const indexHtml = fs.readFileSync(indexPath, "utf8");
  assert.ok(indexHtml.includes('path: "skyscraper-elevators.html"'));
});

test("variable skyscraper heights (6 to 60 floors) and lift counts (1 to 12) preserve passenger conservation and capacity", () => {
  const { api } = createSimHarness();
  const configs = [
    { floors: 6, lifts: 1, capacity: 6, pattern: "random", rate: 30, duration: 240, meetings: 1, meetingSize: 15, meetingFloor: 5, meetingTarget: "lobby", seed: "small-tower" },
    { floors: 25, lifts: 5, capacity: 10, pattern: "balanced", rate: 60, duration: 300, meetings: 2, meetingSize: 30, meetingFloor: 0, meetingTarget: "lobby", seed: "mid-tower" },
    { floors: 60, lifts: 12, capacity: 14, pattern: "morning", rate: 120, duration: 300, meetings: 2, meetingSize: 40, meetingFloor: 45, meetingTarget: "mixed", seed: "mega-tower" }
  ];

  for (const cfg of configs) {
    const scenario = api.generateScenario(cfg);
    assert.ok(scenario.arrivals.length > 0, "Should spawn passengers");
    for (const p of scenario.arrivals) {
      assert.ok(p.origin >= 1 && p.origin <= cfg.floors, "origin in bounds");
      assert.ok(p.destination >= 1 && p.destination <= cfg.floors, "destination in bounds");
      assert.notEqual(p.origin, p.destination, "origin and destination differ");
    }

    for (const algo of api.ALGORITHMS) {
      const sim = new api.ElevatorSimulation(cfg, scenario, algo.id);
      assert.equal(sim.lifts.length, cfg.lifts);
      for (let i = 0; i < cfg.duration * 10; i++) {
        sim.step(0.1);
        for (const lift of sim.lifts) {
          assert.ok(lift.passengers.length <= cfg.capacity, `${algo.id} exceeded lift capacity`);
          assert.ok(lift.floor >= 1 - 1e-6 && lift.floor <= cfg.floors + 1e-6, `${algo.id} lift out of shaft bounds`);
        }
      }
      const summary = sim.getSummary();
      assert.equal(
        summary.delivered + summary.waiting + summary.riding,
        summary.spawned,
        `Passenger conservation failed for ${algo.id} (${cfg.floors}F/${cfg.lifts}L)`
      );
      assert.ok(summary.delivered > 0, `${algo.id} should deliver passengers`);
    }
  }
});

test("empty lifts keep approaching their pickup without dispatch oscillation in either passenger direction", () => {
  const { api } = createSimHarness();
  for (const algorithm of ["demand-weighted", "look-nearest"]) {
    for (const destination of [1, 18]) {
      const sim = new api.ElevatorSimulation(api.PRESETS.office, { arrivals: [], surges: [] }, algorithm);
      const startFloors = [1, 6, 11, 15];
      sim.lifts.forEach((lift, index) => { lift.floor = startFloors[index]; });
      sim.spawnPassenger({ id: 1, arrivalTime: 0, origin: 4, destination });
      const passenger = sim.waitingByFloor[4][0];
      const approaching = sim.lifts[1];
      let distance = 2;
      for (let i = 0; i < 20 && passenger.boardTime === null; i++) {
        sim.step();
        const nextDistance = Math.abs(approaching.floor - 4);
        assert.ok(nextDistance < distance || passenger.boardTime !== null,
          `${algorithm}, destination ${destination}: the nearest empty car must progress on every tick`);
        distance = nextDistance;
        for (const lift of sim.lifts) {
          if (lift !== approaching) {
            assert.equal(lift.floor, startFloors[lift.id - 1],
              `${algorithm}: idle cars must not repeatedly steal this pickup`);
          }
        }
      }
      assert.notEqual(passenger.boardTime, null, `${algorithm}: passenger boards within the direct approach time`);
      assert.equal(approaching.passengers[0], passenger);
    }
  }
});

test("idle surge-aware and zoned lifts finish parking at a floor instead of hesitating between floors", () => {
  const { api } = createSimHarness();
  for (const [algorithm, start, home] of [["demand-weighted", 5.6, 6], ["zoned", 1.4, 1]]) {
    const sim = new api.ElevatorSimulation(api.PRESETS.office, { arrivals: [], surges: [] }, algorithm);
    const lift = sim.lifts[1];
    lift.floor = start;
    for (let i = 0; i < 20; i++) sim.step();
    assert.equal(lift.floor, home, `${algorithm}: car parks exactly at the floor`);
    assert.equal(lift.state, "idle");
    assert.equal(lift.targetFloor, null);
  }
});

test("stationary pickups at the lobby, intermediate floors and top floor happen before departure for every algorithm", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 6, lifts: 1 };
  const failures = [];
  for (const { id } of api.ALGORITHMS) {
    for (const [origin, destination] of [[1, 6], [3, 6], [3, 1], [6, 1]]) {
      const sim = new api.ElevatorSimulation(cfg, { arrivals: [], surges: [] }, id);
      const lift = sim.lifts[0];
      lift.floor = origin;
      if (id === "sweep") lift.sweepDir = destination > origin ? 1 : -1;
      sim.spawnPassenger({ id: 1, arrivalTime: 0, origin, destination });
      sim.step();
      if (lift.floor !== origin || lift.passengers.length !== 1 || lift.state !== "doors") {
        failures.push(`${id}: ${origin} -> ${destination} left without boarding`);
      }
    }
  }
  assert.deepEqual(failures, []);
});

test("an open-door boarding window admits new eligible passengers without restarting the stop or exceeding capacity", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 6, lifts: 1, capacity: 4 };
  const failures = [];
  for (const { id } of api.ALGORITHMS) {
    const sim = new api.ElevatorSimulation(cfg, {
      arrivals: [0.1, 1, 1.1, 1.2, 1.3].map((arrivalTime, i) => ({
        id: i + 1, arrivalTime, origin: 1, destination: 6
      })), surges: []
    }, id);
    for (let i = 0; i < 15; i++) sim.step();
    const lift = sim.lifts[0];
    if (lift.floor !== 1 || lift.passengers.length !== 4 || sim.activeWaitingCount !== 1) {
      failures.push(`${id}: did not fill available space during the original boarding window`);
    }
    assert.ok(lift.passengers.length <= cfg.capacity, `${id}: car capacity exceeded`);
    assert.equal(lift.stopsCount, 1, `${id}: late boarding must not count as another stop`);
    for (let i = 0; i < 25; i++) sim.step();
    if (lift.floor <= 1 || lift.stopsCount !== 1) {
      failures.push(`${id}: late boarding restarted the complete door cycle`);
    }
  }
  assert.deepEqual(failures, []);
});

test("FIFO retains its pickup while boarding but still skips intermediate hall calls", () => {
  const { api } = createSimHarness();
  const sim = new api.ElevatorSimulation(
    { ...api.PRESETS.office, floors: 6, lifts: 1 },
    { arrivals: [
      { id: 1, arrivalTime: 0.1, origin: 1, destination: 6 },
      { id: 2, arrivalTime: 0.2, origin: 3, destination: 5 },
      { id: 3, arrivalTime: 1, origin: 1, destination: 4 }
    ], surges: [] }, "fifo"
  );
  for (let i = 0; i < 12; i++) sim.step();
  const first = sim.lifts[0].passengers.find((p) => p.id === 1);
  const late = sim.lifts[0].passengers.find((p) => p.id === 3);
  const intermediate = sim.waitingByFloor[3][0];
  assert.ok(late, "FIFO must collect the late lobby arrival while its pickup doors are open");
  assert.equal(late.boardTime, 1);
  for (let i = 0; i < 2000 && sim.deliveredCount < 3; i++) sim.step();
  assert.equal(sim.deliveredCount, 3);
  assert.ok(intermediate.boardTime >= first.exitTime, "FIFO completes its batch before collecting an intermediate call");
});

test("all algorithms clear 480 finite-demand configuration cases without lost passengers, capacity violations or deadlocks", (t) => {
  const { api } = createSimHarness();
  const patterns = ["balanced", "morning", "evening", "lunch", "random"];
  const failures = [];
  let cases = 0;
  for (const floors of [6, 60]) {
    for (const lifts of [1, 12]) {
      for (const capacity of [4, 24]) {
        for (const [patternIndex, pattern] of patterns.entries()) {
          for (const meetingTarget of ["lobby", "mixed"]) {
            const cfg = { ...api.PRESETS.office, floors, lifts, capacity, pattern, meetingTarget,
              duration: 1800, rate: capacity === 4 ? 6 : 150, meetings: 1, meetingSize: 5,
              meetingFloor: [0, 2, floors][patternIndex % 3],
              seed: `service-matrix-${floors}-${lifts}-${capacity}-${pattern}-${meetingTarget}` };
            const source = api.generateScenario({ ...cfg, duration: 120 });
            const arrivals = [
              ...source.arrivals.filter((p) => !p.isMeeting).slice(0, 8)
                .map((p, i) => ({ ...p, arrivalTime: 0.1 + i * 0.2 })),
              ...source.arrivals.filter((p) => p.isMeeting).map((p, i) => ({ ...p, arrivalTime: 3 + i * 0.2 }))
            ].sort((a, b) => a.arrivalTime - b.arrivalTime);
            const liftServiceEvents = patternIndex % 2 === 0 ? [] : [
              ...Array.from({ length: lifts }, (_, i) => ({ time: 2, liftId: i + 1, inService: false })),
              { time: 6, liftId: lifts, inService: true },
              ...Array.from({ length: lifts - 1 }, (_, i) => ({ time: 12, liftId: i + 1, inService: true }))
            ];
            for (const { id } of api.ALGORITHMS) {
              const label = `${id}, ${floors}F/${lifts}L/cap${capacity}, ${pattern}/${meetingTarget}`;
              const sim = new api.ElevatorSimulation(cfg, { arrivals, surges: source.surges, liftServiceEvents }, id);
              const passengers = new Map();
              for (let step = 0; !sim.done; step++) {
                const cursor = sim.arrivalCursor;
                sim.step();
                if (sim.arrivalCursor !== cursor) {
                  for (const p of [...sim.waitingByFloor.flat(), ...sim.lifts.flatMap((lift) => lift.passengers)]) {
                    passengers.set(p.id, p);
                  }
                }
                if (step % 10 === 0) {
                  const waiting = sim.waitingByFloor.reduce((sum, queue) => sum + queue.length, 0);
                  const riding = sim.lifts.reduce((sum, lift) => sum + lift.passengers.length, 0);
                  assert.equal(waiting, sim.activeWaitingCount, `${label}: queue accounting`);
                  assert.equal(waiting + riding + sim.deliveredCount, sim.spawnedCount, `${label}: passenger conservation`);
                  for (const lift of sim.lifts) {
                    assert.ok(lift.passengers.length <= capacity, `${label}: capacity exceeded`);
                    assert.ok(Number.isFinite(lift.floor) && lift.floor >= 1 && lift.floor <= floors, `${label}: invalid car position`);
                  }
                }
                if (sim.deliveredCount === arrivals.length && sim.liftServiceCursor === liftServiceEvents.length) break;
              }
              assert.equal(passengers.size, arrivals.length, `${label}: every arrival was tracked`);
              if (sim.deliveredCount !== arrivals.length || [...passengers.values()].some((p) => p.exitTime === null)) {
                failures.push(`${label}: ${arrivals.length - sim.deliveredCount} unfinished`);
              }
              cases++;
            }
          }
        }
      }
    }
  }
  t.diagnostic(`${cases} finite-demand scenarios exercised all six algorithms, five traffic patterns, both meeting goals and service restoration.`);
  assert.deepEqual(failures, []);
});

test("all algorithms deliver live crowds from the lobby, intermediate and top floors for both meeting goals and size limits", (t) => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 6, lifts: 2, capacity: 4, duration: 1800 };
  const failures = [];
  let cases = 0;
  for (const { id } of api.ALGORITHMS) {
    for (const floor of [1, 3, 6]) {
      for (const target of ["lobby", "mixed"]) {
        for (const size of [5, 80]) {
          const label = `${id}, Floor ${floor}, ${target}, ${size} passengers`;
          const sim = new api.ElevatorSimulation(cfg, { arrivals: [], surges: [] }, id);
          sim.injectManualSurge(floor, size, target);
          const arrivals = [...sim.arrivals, ...sim.waitingByFloor.flat()];
          assert.equal(arrivals.length, size, `${label}: exact crowd size`);
          assert.ok(arrivals.every((p) => p.origin === floor && p.destination !== floor &&
            p.destination >= 1 && p.destination <= cfg.floors), `${label}: valid trips`);
          if (target === "lobby" && floor !== 1 && arrivals.some((p) => p.destination !== 1)) {
            failures.push(`${label}: exit-to-lobby option generated another destination`);
          }
          while (!sim.done && sim.deliveredCount < size) {
            sim.step();
            assert.ok(sim.lifts.every((lift) => lift.passengers.length <= cfg.capacity), `${label}: capacity exceeded`);
          }
          assert.equal(sim.meetingSpawned, size, `${label}: all crowd members arrived`);
          assert.equal(sim.meetingDelivered, size, `${label}: all crowd members delivered`);
          assert.equal(sim.activeWaitingCount, 0, `${label}: no stranded crowd`);
          cases++;
        }
      }
    }
  }
  t.diagnostic(`${cases} live-crowd scenarios covered all algorithms, both meeting goals, 5/80-person waves and lobby/upper-floor origins.`);
  assert.deepEqual(failures, []);
});

test("meeting controls explain upper-floor travel when a crowd starts in the lobby", () => {
  const { api, element } = createSimHarness();
  element("surge-floor").value = "1";
  element("surge-floor").dispatch("change");
  assert.match(element("surge-lobby-target").textContent, /upper floors/i);
  element("trigger-surge").dispatch("click");
  assert.match(element("surge-status").textContent, /leaving the Lobby for upper floors/);
  const { liveSim } = api.getState();
  const crowd = [...liveSim.arrivals, ...liveSim.waitingByFloor.flat()].filter((p) => p.isMeeting && p.origin === 1);
  assert.ok(crowd.length > 0 && crowd.every((p) => p.destination > 1));
  element("surge-floor").value = "3";
  element("surge-floor").dispatch("change");
  assert.equal(element("surge-lobby-target").textContent, "Exit to Lobby (1F)");
});

test("all algorithms preserve capacity and passenger accounting at traffic, meeting and duration limits", (t) => {
  const { api } = createSimHarness();
  const profiles = [
    { floors: 6, lifts: 1, capacity: 4, pattern: "morning", rate: 150, duration: 120,
      meetings: 8, meetingSize: 80, meetingFloor: 6, meetingTarget: "lobby", seed: "overloaded-lobby" },
    { floors: 60, lifts: 12, capacity: 24, pattern: "evening", rate: 6, duration: 1800,
      meetings: 0, meetingSize: 5, meetingFloor: 0, meetingTarget: "mixed", seed: "long-tall-tower" },
    { floors: 60, lifts: 12, capacity: 4, pattern: "lunch", rate: 150, duration: 120,
      meetings: 8, meetingSize: 80, meetingFloor: 0, meetingTarget: "mixed", seed: "overloaded-mixed" }
  ];
  for (const cfg of profiles) {
    const scenario = api.generateScenario(cfg);
    assert.equal(scenario.surges.length, cfg.meetings);
    assert.equal(scenario.arrivals.filter((p) => p.isMeeting).length, cfg.meetings * cfg.meetingSize);
    for (const { id } of api.ALGORITHMS) {
      const label = `${id}, ${cfg.seed}`;
      const sim = new api.ElevatorSimulation(cfg, scenario, id);
      while (!sim.done) {
        sim.step();
        if (Math.round(sim.time * 10) % 10 === 0) {
          const waiting = sim.waitingByFloor.reduce((sum, queue) => sum + queue.length, 0);
          const riding = sim.lifts.reduce((sum, lift) => sum + lift.passengers.length, 0);
          assert.equal(waiting, sim.activeWaitingCount, `${label}: waiting count`);
          assert.equal(sim.spawnedCount, sim.deliveredCount + waiting + riding, `${label}: passenger conservation`);
          for (const lift of sim.lifts) {
            assert.ok(lift.passengers.length <= cfg.capacity, `${label}: capacity`);
            assert.ok(lift.floor >= 1 && lift.floor <= cfg.floors, `${label}: shaft bounds`);
          }
        }
      }
      assert.equal(sim.time, cfg.duration, `${label}: run ends at the selected duration`);
      assert.equal(sim.spawnedCount, scenario.arrivals.length, `${label}: every scheduled arrival spawned`);
      assert.ok(sim.deliveredCount > 0, `${label}: cars make delivery progress even when demand exceeds capacity`);
    }
  }
  t.diagnostic("18 full-traffic runs covered 6/60 floors, 1/12 lifts, capacity 4/24, rate 6/150, 0/8 meetings and duration 120/1800.");
});

test("every playback speed and live algorithm selector matches the deterministic benchmark engine", (t) => {
  const { api, element, nextFrame } = createSimHarness();
  for (const { id } of api.ALGORITHMS) {
    for (const speed of [1, 2, 4, 8, 16]) {
      element("active-algorithm").value = id;
      element("active-algorithm").dispatch("change");
      element("cfg-speed").value = String(speed);
      element("cfg-speed").dispatch("change");
      nextFrame()(0);
      for (let frame = 1; frame <= 20; frame++) nextFrame()(frame * 100);
      const { config, liveSim } = api.getState();
      assert.ok(Math.abs(liveSim.time - 2 * speed) < 0.100001, `${id}, ${speed}x: playback rate`);
      const replay = new api.ElevatorSimulation(config, api.generateScenario(config), id);
      for (let step = 0; step < Math.round(liveSim.time * 10); step++) replay.step();
      const actual = liveSim.getSummary();
      const expected = replay.getSummary();
      for (const field of ["delivered", "spawned", "waiting", "riding", "avgWait", "avgTrip", "overallFrustration"]) {
        assert.equal(actual[field], expected[field], `${id}, ${speed}x: ${field} matches headless execution`);
      }
    }
  }
  t.diagnostic("30 live-playback combinations covered all algorithms at 1x, 2x, 4x, 8x and 16x.");
});

test("forced meeting exit surges spawn crowds on the chosen floor heading to the lobby and can be injected live", () => {
  const { api } = createSimHarness();
  const cfg = {
    floors: 20, lifts: 4, capacity: 10, pattern: "balanced",
    rate: 12, duration: 300, meetings: 0, meetingSize: 30,
    meetingFloor: 0, meetingTarget: "lobby", seed: "meeting-test"
  };
  const scenario = api.generateScenario(cfg);
  const sim = new api.ElevatorSimulation(cfg, scenario, "demand-weighted");

  // Run 20 seconds then force a 35-person meeting exit on Floor 14
  for (let i = 0; i < 200; i++) sim.step(0.1);
  const beforeMeeting = sim.meetingSpawned;
  sim.injectManualSurge(14, 35, "lobby");

  // Advance 15 seconds so the entire meeting wave has spilled into Floor 14 lobby
  for (let i = 0; i < 150; i++) sim.step(0.1);
  assert.equal(sim.meetingSpawned - beforeMeeting, 35, "All 35 meeting attendees spawned");

  // Continue simulation so lifts clear the meeting crowd
  for (let i = 0; i < 1500; i++) sim.step(0.1);
  const summary = sim.getSummary();
  assert.equal(summary.meetingDelivered, 35, "All 35 meeting exit passengers should be delivered");
});

test("benchmark runs deterministically across all 6 algorithms and ranks highest passenger throughput first", () => {
  const { api } = createSimHarness();
  const cfg = api.PRESETS.conference;

  const bench1 = api.runBenchmarkSuite(cfg, []);
  const bench2 = api.runBenchmarkSuite(cfg, []);

  assert.equal(bench1.results.length, 6);
  // Exact reproducibility check
  assert.deepEqual(
    bench1.results.map((r) => [r.meta.id, r.delivered, Number(r.avgWait.toFixed(2)), r.overallFrustration]),
    bench2.results.map((r) => [r.meta.id, r.delivered, Number(r.avgWait.toFixed(2)), r.overallFrustration])
  );

  // Ranked descending by delivered passengers
  for (let i = 1; i < bench1.results.length; i++) {
    assert.ok(
      bench1.results[i - 1].delivered >= bench1.results[i].delivered,
      "Benchmark results must be sorted by passengers moved descending"
    );
  }

  // Under heavy conference exits + stress test, the best smart algorithm should outperform FIFO baseline
  const stressBench = api.runBenchmarkSuite(api.PRESETS.stress, []);
  const winner = stressBench.results[0];
  const fifo = stressBench.results.find((r) => r.meta.id === "fifo");
  assert.ok(winner.delivered > fifo.delivered, `Expected winner (${winner.meta.id}: ${winner.delivered}) to beat FIFO (${fifo.delivered}) under heavy load`);
});

test("waiting frustration is more sensitive and accelerates beyond 30 seconds", () => {
  const { api } = createSimHarness();
  const sim = new api.ElevatorSimulation(api.PRESETS.office, { arrivals: [], surges: [] }, "fifo");
  assert.equal(sim.getSummary().overallFrustration, 0);
  sim.spawnPassenger({ id: 1, arrivalTime: 0, origin: 20, destination: 1 });
  for (const [seconds, score] of [[15, 15], [30, 30], [60, 75], [90, 100], [300, 100]]) {
    sim.time = seconds;
    assert.equal(sim.getSummary().activeFrustration, score, `${seconds}s waiting scores ${score}`);
    assert.equal(sim.getSummary().overallFrustration, score);
  }
});

test("riding only adds frustration beyond the direct journey allowance, equally for short and tall trips", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 60 };
  const sim = new api.ElevatorSimulation(cfg, { arrivals: [], surges: [] }, "look-nearest");
  for (const [destination, directRideTime] of [[2, 3.375], [60, 39.625]]) {
    const passenger = { arrivalTime: 0, boardTime: 0, exitTime: null, origin: 1, destination };
    sim.time = directRideTime;
    assert.equal(sim.getPassengerFrustration(passenger), 0, "Normal travel and boarding are not penalised");
    sim.time = directRideTime + 60;
    assert.ok(Math.abs(sim.getPassengerFrustration(passenger) - 30) < 1e-9,
      "60s extra riding adds 30 points at any building height");
    sim.time = directRideTime + 300;
    assert.equal(sim.getPassengerFrustration(passenger), 100, "Excess riding alone can reach the cap");
  }

  const directSim = new api.ElevatorSimulation(cfg, {
    arrivals: [{ id: 1, arrivalTime: 0.1, origin: 1, destination: 60 }], surges: []
  }, "fifo");
  for (let i = 0; i < 1000 && directSim.deliveredCount === 0; i++) directSim.step();
  assert.equal(directSim.deliveredCount, 1);
  assert.equal(directSim.getSummary().overallFrustration, 0, "A real uninterrupted journey incurs no ride-delay penalty");
});

test("live frustration excludes completed journeys while run metrics retain them and exclude future arrivals", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, lifts: 1 };
  const sim = new api.ElevatorSimulation(cfg, {
    arrivals: [{ id: 99, arrivalTime: 500, origin: 1, destination: 2 }], surges: []
  }, "look-nearest");
  sim.spawnPassenger({ id: 1, arrivalTime: 0, origin: 1, destination: 2 });
  sim.time = 30;
  assert.equal(sim.getSummary().activeFrustration, 30);
  sim.processFloorStop(sim.lifts[0], 1);
  assert.equal(sim.getSummary().activeFrustration, 30, "Boarding does not reset the wait penalty");
  sim.time = 33.375;
  assert.equal(sim.getSummary().activeFrustration, 30, "Direct ride time does not add a penalty");
  sim.time = 93.375;
  assert.equal(sim.getSummary().activeFrustration, 60, "Extra ride delay adds to the wait penalty");
  sim.processFloorStop(sim.lifts[0], 2);
  assert.equal(sim.getSummary().activePassengers, 0);
  assert.equal(sim.getSummary().activeFrustration, 0);
  assert.equal(sim.getSummary().overallFrustration, 60);
  sim.spawnPassenger({ id: 2, arrivalTime: sim.time, origin: 3, destination: 1 });
  assert.equal(sim.getSummary().activeFrustration, 0, "A completed journey cannot affect live frustration");
  assert.equal(sim.getSummary().overallFrustration, 30, "Completed journeys remain in the run average");
  assert.equal(sim.getSummary().activeHighlyFrustratedPct, 0);
  assert.equal(sim.getSummary().overallHighlyFrustratedPct, 50);
  sim.time = 153.375;
  assert.equal(sim.getSummary().activeFrustration, 75);
  assert.equal(sim.getSummary().overallFrustration, 67.5);
  assert.equal(sim.getSummary().activeHighlyFrustratedPct, 100);
  assert.equal(sim.getSummary().overallHighlyFrustratedPct, 100);
  sim.time = 300;
  assert.equal(sim.getSummary().activeFrustration, 100);
  assert.equal(sim.getSummary().overallFrustration, 80);
  assert.equal(sim.spawnedCount, 2, "Future arrivals are excluded from both denominators");
  sim.processFloorStop(sim.lifts[0], 3);
  sim.time = 304;
  sim.processFloorStop(sim.lifts[0], 1);
  sim.time = 450;
  assert.equal(sim.getSummary().activePassengers, 0);
  assert.equal(sim.getSummary().activeHighlyFrustratedPct, 0);
  assert.equal(sim.getSummary().overallFrustration, 80, "Completed scores stop accumulating");
  assert.equal(sim.getSummary().overallHighlyFrustratedPct, 100);
});

test("highly frustrated percentage includes riders at the 50-point boundary and uses all active journeys", () => {
  const { api } = createSimHarness();
  const sim = new api.ElevatorSimulation(api.PRESETS.office, { arrivals: [], surges: [] }, "look-nearest");
  sim.spawnPassenger({ id: 1, arrivalTime: 0, origin: 1, destination: 3 });
  sim.time = 20;
  sim.processFloorStop(sim.lifts[0], 1);
  sim.time = 82;
  assert.equal(sim.getSummary().activeFrustration, 49);
  assert.equal(sim.getSummary().activeHighlyFrustratedPct, 0);
  sim.time = 84;
  assert.equal(sim.getSummary().activeFrustration, 50);
  assert.equal(sim.getSummary().activeHighlyFrustratedPct, 100);
  sim.spawnPassenger({ id: 2, arrivalTime: 84, origin: 20, destination: 1 });
  assert.equal(sim.getSummary().activePassengers, 2);
  assert.equal(sim.getSummary().activeFrustration, 25, "Waiting and riding passengers both contribute");
  assert.equal(sim.getSummary().activeHighlyFrustrated, 1);
  assert.equal(sim.getSummary().activeHighlyFrustratedPct, 50);
  assert.equal(sim.getSummary().overallHighlyFrustratedPct, 50);
});

test("live frustration panel and benchmark scores update and reset with the simulation", () => {
  const { api, element, nextFrame } = createSimHarness();
  assert.equal(element("frustration-level").textContent, "No active journeys");
  assert.equal(element("stat-frustration").textContent, "—");
  assert.equal(element("stat-run-frustration").textContent, "—");
  assert.equal(element("frustration-high-active").textContent, "—");
  const { liveSim, lastBenchmark } = api.getState();
  liveSim.spawnPassenger({ id: 10000, arrivalTime: 0, origin: 1, destination: 2 });
  liveSim.processFloorStop(liveSim.lifts[0], 1);
  liveSim.time = 3.375;
  liveSim.processFloorStop(liveSim.lifts[0], 2);
  liveSim.spawnPassenger({ id: 10001, arrivalTime: liveSim.time, origin: 20, destination: 1 });
  liveSim.time = 63.375;
  nextFrame()(0);
  assert.equal(element("stat-frustration").textContent, "75.0", "Past happy journeys do not dilute the headline");
  assert.equal(element("stat-run-frustration").textContent, "37.5 / 100");
  assert.equal(element("frustration-high-active").textContent, "100.0% (1/1)");
  assert.equal(element("frustration-high-run").textContent, "50.0%");
  assert.equal(element("frustration-level").textContent, "Severe frustration");
  assert.equal(element("frustration-card").dataset.level, "severe");
  assert.equal(element("frustration-fill").style.width, "75.0%");
  assert.equal(element("frustration-meter").attributes["aria-valuenow"], "75.0");
  assert.match(element("frustration-summary").textContent, /1 active passengers: 1 waiting, 0 riding\. 1 completed journeys excluded/);

  const scores = lastBenchmark.results.map((r) => r.overallFrustration);
  assert.ok(scores.every((score) => Number.isFinite(score) && score >= 0 && score <= 100));
  assert.ok(scores.some((score) => score > 0));
  assert.equal(element("verdict-frustration").textContent, `${scores[0].toFixed(1)} / 100`);
  const rows = element("benchmark-body").children;
  rows.forEach((row, i) => {
    assert.equal(row.children[8].textContent, scores[i].toFixed(1));
    const highPct = lastBenchmark.results[i].overallHighlyFrustratedPct;
    assert.ok(highPct >= 0 && highPct <= 100);
    assert.equal(row.children[9].textContent, `${highPct.toFixed(1)}%`);
  });

  liveSim.processFloorStop(liveSim.lifts[0], 20);
  liveSim.time += 15;
  liveSim.processFloorStop(liveSim.lifts[0], 1);
  element("pause").dispatch("click");
  assert.equal(element("stat-frustration").textContent, "—", "No active journeys is not a zero-frustration claim");
  assert.equal(element("frustration-level").textContent, "No active journeys");
  assert.equal(element("frustration-card").dataset.level, "none");
  assert.equal(element("frustration-meter").attributes["aria-valuetext"], "No active journeys");
  assert.equal(element("frustration-high-active").textContent, "—");
  assert.equal(element("frustration-high-run").textContent, "50.0%");
  assert.ok(liveSim.getSummary().overallFrustration > 0);

  element("restart").dispatch("click");
  assert.equal(element("stat-frustration").textContent, "—");
  assert.equal(element("stat-run-frustration").textContent, "—");
  assert.equal(element("frustration-high-run").textContent, "—");
  assert.equal(element("frustration-meter").attributes["aria-valuenow"], "0.0");
  assert.equal(element("frustration-fill").style.width, "0.0%");
  assert.equal(element("frustration-level").textContent, "No active journeys");
});

test("offline lifts finish onboard journeys without new pickups, park, and resume after restoration for every algorithm", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 6, lifts: 1, duration: 300 };
  for (const { id } of api.ALGORITHMS) {
    const sim = new api.ElevatorSimulation(cfg, { arrivals: [], surges: [] }, id);
    sim.spawnPassenger({ id: 1, arrivalTime: 0, origin: 1, destination: 4 });
    sim.spawnPassenger({ id: 2, arrivalTime: 0, origin: 1, destination: 6 });
    for (let i = 0; i < 1000 && sim.lifts[0].passengers.length < 2; i++) sim.step();
    const lift = sim.lifts[0];
    assert.equal(lift.passengers.length, 2, `${id}: test riders boarded`);
    sim.setLiftService(lift.id, false);
    sim.spawnPassenger({ id: 3, arrivalTime: sim.time, origin: 3, destination: 6 });
    sim.spawnPassenger({ id: 4, arrivalTime: sim.time, origin: 4, destination: 6 });
    sim.spawnPassenger({ id: 5, arrivalTime: sim.time, origin: 1, destination: 6 });
    for (let i = 0; i < 1000 && lift.state !== "out-of-service"; i++) {
      sim.step();
      assert.equal(sim.waitTimes.length, 2, `${id}: no pickups while draining, including at a drop-off floor`);
    }
    assert.equal(sim.deliveredCount, 2, `${id}: all onboard riders delivered`);
    assert.equal(sim.activeWaitingCount, 3);
    assert.equal(lift.state, "out-of-service");
    assert.equal(lift.floor, 6);
    const parkedDistance = lift.floorsTravelled;
    for (let i = 0; i < 100; i++) sim.step();
    assert.equal(lift.floorsTravelled, parkedDistance, `${id}: parked car stays still`);
    sim.setLiftService(lift.id, true);
    for (let i = 0; i < 1500 && sim.deliveredCount < 5; i++) sim.step();
    assert.equal(sim.deliveredCount, 5, `${id}: restored car collects waiting passengers`);
    assert.equal(sim.activeWaitingCount, 0);
    assert.equal(lift.passengers.length, 0);
  }
});

test("all lifts can be offline: empty moving cars park at the next floor, queues accumulate, and service recovers", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 10, lifts: 2, duration: 300 };
  for (const { id } of api.ALGORITHMS) {
    const sim = new api.ElevatorSimulation(cfg, {
      arrivals: [{ id: 1, arrivalTime: 1, origin: 10, destination: 1 }], surges: []
    }, id);
    const moving = sim.lifts[0];
    moving.floor = 2.4;
    moving.direction = 1;
    moving.state = "moving";
    moving.targetFloor = 9;
    for (const lift of sim.lifts) sim.setLiftService(lift.id, false);
    for (let i = 0; i < 200; i++) sim.step();
    assert.equal(moving.floor, 3, `${id}: no empty car left between floors`);
    assert.ok(sim.lifts.every((lift) => lift.state === "out-of-service"));
    assert.equal(sim.activeWaitingCount, 1);
    assert.equal(sim.waitTimes.length, 0);
    assert.ok(sim.getSummary().overallFrustration > 0);
    assert.equal(sim.availableLifts.length, 0);
    assert.equal(sim.waitingByFloor[10][0].assignedLiftId, null);

    sim.setLiftService(2, true);
    for (let i = 0; i < 1500 && sim.deliveredCount === 0; i++) sim.step();
    assert.equal(sim.deliveredCount, 1, `${id}: a single restored car serves even the former offline zone`);
    assert.equal(sim.getSummary().spawned, 1);
    assert.equal(moving.state, "out-of-service");
    assert.equal(moving.floor, 3);
  }
});

test("destination dispatch releases offline car assignments and routes waiting riders to the remaining car", () => {
  const { api } = createSimHarness();
  const sim = new api.ElevatorSimulation(
    { ...api.PRESETS.office, floors: 10, lifts: 2 }, { arrivals: [], surges: [] }, "destination-dispatch"
  );
  sim.spawnPassenger({ id: 1, arrivalTime: 0, origin: 1, destination: 10 });
  const passenger = sim.waitingByFloor[1][0];
  const assignedId = passenger.assignedLiftId;
  assert.ok(assignedId !== null);
  sim.setLiftService(assignedId, false);
  assert.equal(passenger.assignedLiftId, null);
  sim.step();
  assert.notEqual(passenger.assignedLiftId, assignedId);
  assert.ok(passenger.assignedLiftId !== null);
  for (let i = 0; i < 1000 && sim.deliveredCount === 0; i++) sim.step();
  assert.equal(sim.deliveredCount, 1);
});

test("benchmarks replay the same timed outages and restoration as live simulations without changing traffic", () => {
  const { api } = createSimHarness();
  const cfg = { ...api.PRESETS.office, floors: 10, lifts: 2, rate: 12, duration: 120, meetings: 0 };
  const events = [
    { time: 60, liftId: 1, inService: true },
    { time: 0, liftId: 1, inService: false },
    { time: 0, liftId: 2, inService: false }
  ];
  const bench = api.runBenchmarkSuite(cfg, [], events);
  const noService = api.runBenchmarkSuite(cfg, [], events.slice(1));
  assert.ok(noService.results.every((result) => result.delivered === 0));
  assert.ok(bench.results.every((result) => result.delivered > 0));
  assert.deepEqual(bench.scenario.arrivals, api.generateScenario(cfg).arrivals, "Outages do not change passenger demand");
  assert.equal(events[0].time, 60, "Replay sorting does not mutate the recorded history");
  for (const result of bench.results) {
    const sim = new api.ElevatorSimulation(cfg, bench.scenario, result.meta.id);
    for (let i = 0; i < 600; i++) sim.step();
    assert.equal(sim.deliveredCount, 0);
    assert.equal(sim.availableLifts.length, 0);
    sim.step();
    assert.equal(sim.availableLifts.length, 1, "Restoration applies at its recorded simulation time");
    while (!sim.done) sim.step();
    const summary = sim.getSummary();
    assert.equal(result.delivered, summary.delivered);
    assert.equal(result.overallFrustration, summary.overallFrustration);
    assert.equal(summary.delivered + summary.waiting + summary.riding, summary.spawned);
  }
});

test("live service buttons remain usable, show status, replay in comparisons, and clear with new settings", () => {
  const { api, element, nextFrame } = createSimHarness();
  const rows = element("lift-pills").children;
  const button = rows[0].children[2];
  button.dispatch("click");
  assert.equal(api.getState().liveSim.lifts[0].inService, false);
  assert.equal(rows[0].children[1].textContent, "Out of service");
  assert.equal(button.textContent, "Restore service");
  assert.equal(button.attributes["aria-label"], "Restore lift 1 to service");
  assert.match(element("lift-service-summary").textContent, /^3 \/ 4/);
  assert.match(element("benchmark-service-note").textContent, /out of date/);
  nextFrame()(0);
  assert.equal(element("lift-pills").children[0].children[2], button, "Animation must not replace focused controls");
  button.dispatch("click");
  assert.equal(api.getState().liveSim.lifts[0].inService, true);
  assert.equal(button.textContent, "Take offline");
  assert.equal(api.getState().liftServiceEvents.length, 2);
  element("rerun-benchmark").dispatch("click");
  assert.equal(api.getState().lastBenchmark.scenario.liftServiceEvents.length, 2);
  assert.match(element("benchmark-service-note").textContent, /Includes 2 timed lift service changes/);
  button.dispatch("click");
  element("restart").dispatch("click");
  assert.equal(api.getState().liveSim.lifts[0].inService, false, "Restart replays time-zero outages");
  element("settings").dispatch("submit");
  assert.equal(api.getState().liftServiceEvents.length, 0);
  assert.ok(api.getState().liveSim.lifts.every((lift) => lift.inService));
  for (const row of element("lift-pills").children) row.children[2].dispatch("click");
  assert.match(element("lift-service-summary").textContent, /All lifts offline/);
  element("rerun-benchmark").dispatch("click");
  assert.equal(element("verdict-title").textContent, "No passengers delivered");
  assert.equal(element("watch-winner").disabled, true, "No false winner when every lift is offline throughout");
  element("lift-pills").children[0].children[2].dispatch("click");
  element("rerun-benchmark").dispatch("click");
  assert.equal(element("watch-winner").disabled, false);
  api.getState().liveSim.done = true;
  element("pause").dispatch("click");
  assert.ok(element("lift-pills").children.every((row) => row.children[2].disabled));
});
