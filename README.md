# Office 365 Security and Admin Scripts

Practical scripts, tools, and simulation assets for Microsoft 365 administration, security operations, and troubleshooting.

## Start Here

- Project wiki: [Get Started](https://github.com/directorcia/Office365/wiki)

## Simulators

Use these interactive simulators to explore Microsoft 365 security scenarios and other models.

| Simulator | What it helps with |
| --- | --- |
| [M365 Login](https://directorcia.github.io/Office365/m365-login-sim.html) | Visualizes Microsoft 365 sign-in behavior, authentication stages, and Conditional Access decision points. |
| [M365 Mail Security](https://directorcia.github.io/Office365/m365-mail-security-sim.html) | Demonstrates Exchange Online and Defender for Office 365 mail flow, filtering, and policy evaluation order. |
| [M365 License Coverage](https://directorcia.github.io/Office365/m365-license-coverage-sim.html) | Compares selected Microsoft 365 products with security and compliance requirements, highlighting illustrative gaps and potential overlaps. |
| [Image Model Comparison](https://directorcia.github.io/Office365/image-comparison.html) | Compares image-generation results from different models, including creation dates and image properties. |
| [Grow Bugs](https://directorcia.github.io/Office365/grow-bugs.html) | Explores bug survival in seeded, configurable habitats with optional evolution and renewable food. |
| [Skyscraper Elevators](https://directorcia.github.io/Office365/skyscraper-elevators.html) | Simulates configurable towers, random passenger arrivals, meeting-exit crowds, and lift outages; compares six dispatch algorithms by throughput, wait times, and passenger frustration. |
| [MSP Help Desk](https://directorcia.github.io/Office365/msp-helpdesk-simulation.html) | Simulates MSP ticket queues, skill tiers, WIP limits, context switching, incident surges, and technician outages; compares seven dispatch strategies by SLA compliance, response/resolution times, and client frustration. |
| [Checkers](https://directorcia.github.io/Office365/checkers-simulation.html) | Play Red, Black, or both sides against a Beginner-to-Expert engine, inspect moves on an advantage curve, run multi-game benchmarks, or pit per-side LLMs (OpenAI, Anthropic, Gemini, DeepSeek, Groq, xAI, OpenRouter, or custom local endpoints) with API verification and visible prompt/reply tracking. |

## Games

- [Checkers / English draughts](https://directorcia.github.io/Office365/checkers-simulation.html) — Play standard 8×8 checkers against the computer, against a friend on one device, or watch a seeded computer match with move-by-move timeline scrubbing, starting-scenario presets, a live evaluation chart, and a multi-game series benchmark. Either computer side can instead use an LLM with its own provider, model, and API key (including OpenAI, Anthropic, Google Gemini, DeepSeek, Groq, xAI Grok, OpenRouter, or a custom OpenAI-compatible endpoint such as Ollama). Each side's **Verify API** button tests its key and model with one potentially billable sample move without changing the current game; its exact prompt, latency, token usage, and result are logged. Changing the provider, model, endpoint, or key invalidates verification. Exact game prompts and replies are displayed; illegal replies and API errors stop play for an explicit retry. Provider error details are displayed with API-key redaction. OpenAI uses `max_completion_tokens` with a 4,096-token budget including reasoning; the model must be available to your API project. Keys stay in page memory, but LLM requests send game data directly to the provider, may incur charges, and require provider browser/CORS support. Only local-engine matches replay deterministically.
  Gemini requests constrain the JSON `move` field to the current position's legal moves and allow up to 8,192 output tokens. Truncated responses are logged and reported explicitly, never treated as moves or replaced by local-engine choices.
- [Tigers in the Snow / Ardennes: Winter Offensive](https://directorcia.github.io/Office365/tigersinsnow/) — A browser-based retro wargame inspired by the Battle of the Bulge.
