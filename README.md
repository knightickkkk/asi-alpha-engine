# ASI Alpha Engine

A Windows runner for two ASI D1 research pipelines. The existing regular engine maintains its local idea reserve. Gunin Midha's original QIP research CLI runs its ASI Power Pool plan, generator, critic, evaluation, repairs, and research memory. QIP candidates take the next available launch slot. An accepted simulation runs to completion under normal operation. The regular queue uses all available slots whenever QIP has no candidate ready.

## Run on your laptop

Stop any previous v7 run with Ctrl+C and wait until PowerShell returns to the prompt. Keep your original Downloads folder with its configuration and results database. Keep ntfy and Tailscale connected for the existing biometric workflow. These commands use Windows PowerShell and the Python launcher your v7 installation already uses.

Download the integration and install its dependencies once:

```powershell
cd "$HOME\Downloads"
Invoke-WebRequest -UseBasicParsing "https://github.com/knightickkkk/asi-alpha-engine/archive/refs/heads/main.zip" -OutFile asi-alpha-engine.zip
Expand-Archive .\asi-alpha-engine.zip -DestinationPath . -Force
cd .\asi-alpha-engine-main
powershell -NoProfile -ExecutionPolicy Bypass -File .\setup.ps1
```

Start both pipelines, including after a restart:

```powershell
cd "$HOME\Downloads\asi-alpha-engine-main"
py -X utf8 .\run_pipeline.py --parallel 24
```

The startup banner reads **ASI regular + original QIP**. Enter BRAIN credentials in this local terminal. The runner reuses the v7 keyring and ntfy settings from `Downloads\alpha_v5_config.json`. Only one launcher should own this database. `--parallel` sets the requested shared maximum. BRAIN can accept fewer jobs.

## Upstream research

Setup downloads the original [Gunin-Midha/QIP](https://github.com/Gunin-Midha/QIP/tree/ebebaba2cd7d8eae108b6712a59a28b5a0f1f9d0) archive at the tested commit into a sibling folder. QIP reads its own `research_plan.pp_asi.yaml`, `agents.yaml`, model selections, operators, thresholds, and repair playbook. The bridge supplies the existing OpenRouter, Gemini and Groq keys to QIP in the process environment. The regular lane and QIP share the providers' account quotas, and each uses its own model pacing.

At first launch the QIP lane downloads the ASI D1 field catalog for the datasets named in the plan. This can take time while regular simulations continue. QIP runs the plan's documented 80-simulation, ten-round invocation repeatedly with persistent research memory. Its own theme expiry stops that lane. The regular engine continues independently. QIP starts with your account's available fields and its own local history. Your friend's private memory and the outputs of earlier runs are separate.

## Results and recovery

- The regular database, log, and workbook stay in `Downloads\results_asi_v7`. The workbook includes a QIP Power Pool sheet for its simulations, with upstream decision and failure class after QIP has saved them. QIP's research decisions are separate from confirmed BRAIN eligibility.
- QIP's full result records, PnL, yearly data, checks, run reports and repair history stay in `results_asi_v7\qip_memory`. Its original client can attach the Power Pool description to a simulated alpha. Final platform submission is manual.
- The queue and simulation locations are persisted before polling. Identical payloads reuse an existing launch. An ambiguous POST with no returned location is held for inspection, to avoid sending it twice. Read `v7_activity.log` if a launch stays unconfirmed.
- A `QIP priority request` means QIP wants a slot. A rate-limit or biometric wait can delay both lanes. A model outage can delay idea generation. Local tests validate the queue and feedback mechanics. Account throughput and pass rate require live measurement.

## Local verification

After setup, run `py -X utf8 -m unittest -v test_priority`. Tests use the actual pinned QIP client and local simulated BRAIN responses. To use a separately installed copy, pass its `alpha_research` directory with `--qip` and set `QIP_PATH` for tests. Use `--home` if your prior v7 config and results live outside Downloads.
