# CMMDataGenerator.bas: handoff notes

Single Excel VBA module (`CMMDataGenerator.bas`, Option Explicit, ~3,100 lines) that generates realistic synthetic CMM data for TMH (transmission) and CLH (clutch). Output follows the Final_Format.xlsx layout. **Never run in Excel yet** (validated only by static lint + Python mocks; LibreOffice would not execute the macro). First job for the next session: import it into Excel and test. Backups v1..v12 were in /home/claude (not in the project).

## Entry point and inputs
`GenerateCMMDataset` prompts (InputBox) for: product, dates, feature-list ranges (TMH and CLH feature lists, columns read once), minimum Cpk. Then `BuildSchedule` -> `GenerateProductData` (TMH, CLH) -> `WriteFinalSheet` + `WriteCheckReport`. Sheets: "TMH Data", "CLH Data", "TMH Check", "CLH Check". All-or-nothing write; app settings saved/restored.

## Schedule
- TMH runs OP10 -> OP20 -> OP30; CLH runs OP10 -> OP20. Each weekday: 6 TMH samples (6 OP30 machines), then 6 CLH samples (6 OP20 machines). Each machine has fixtures F1/F2; last-op fixture alternates daily. Upstream machine/fixture are random per part.
- DMC = prefix + die + DDMYY + 4 digits (= BENCHNUMBER). MC_DATE = production day. Labels like "30.4 F1". Time in seconds with carry past midnight; night-shift flag.
- Open question: memory says the CMM measures fixture 1 parts and gauging covers fixture 2, but the schedule alternates F1/F2 daily. User did not change it.

## Generation rules
- All values rounded to 4 decimals (CMM resolution).
- Cpk per group (2026-12-12): the minimum Cpk applies to each machine+fixture (hole positions, TP, concentricity, other features) or each machine (diameters); cast/temperature use all parts. Groups with MIN_GROUP_PARTS (8)+ parts use their own sigma. Generation adapts the spread (spreadScale, NextSpreadScale) until the worst group lands in the band. TP axes are built from error sources (GenerateTpFromCauses), each a share of the radius budget tol/2: fixture locating 0.4 (per machine+fixture, random direction, drawn at 50-100%), machine 0.2 (shared by both fixtures), drift 0.2 (tool wear 60%: builds up over a 15-45 day tool life and resets at a tool change; thermal 40%: cosine through the day, peak 15:00), plus part-to-part noise sized so the worst machine+fixture meets the target (floor 0.03 x budget; if the floor cannot meet it, fixed sources are scaled back by 10% steps). Outliers 0.5%. Groups with fewer than 8 parts are judged on their own mean with the pooled within-group sigma. Check report adds 'Worst group Cpk' and 'Cpk per'; Cpk status uses the worst group; 'Cpk' column stays all parts.
- Cpk: user minimum; each feature gets Cpk in [min, min+1]; data redrawn up to 300 times until observed Cpk is met. Tier table "0.015:1,0.03:1.33" lowers Cpk for tight bands. TP and concentricity use upper-only Cpk.
- TP groups: DRF row takes the zero-tolerance X/Y/Z rows above as axes; TP = 2*sqrt(sum dev^2) from rounded axes. Concentricity groups use the older axis-limit method.
- Concentricity groups (no DRF): a row containing "CONC" claims nearest X/Y/Z rows within 6 rows; axis limit = 0.35 x conc upper limit, capped at the axis's tolerance; min Cpk 1.0; fixtures pushed apart (gFixtureSplit 0.3).
- Linked concentricity pair (clutch only): `1H300_109MM_CONC_TO_W` and `DATUM_M_CONC_TO_W` (same CNC tool): differ by <= 0.0015, Y/Z same signs and near-same angle, level climbs per station toward 0.034-0.039, never > 0.042, reaction adjustment above 0.034 drops it to 0.012-0.028. Cpk not enforced. Each machine+fixture station has an independent level history (same-day F1 vs F2 can differ by ~0.025).
- Trends: station (machine+fixture) profiles with regimes of 7-28 days, steady or drifting (40%), with resets (restart spread REGIME_RESET_SPREAD = 1, so stations stay apart). Station share of variance: drifting 0.85, fixed-offset 0.6 (was 0.75/0.35), so machines differ more on the same day. Diameters (last word "D") use per-machine wear that only drifts down (30-120 day regimes, 40% drift, 30% reset), applying to both fixtures of the machine. Fixed-offset features get a level per station.
- Feature mean (non-TP, `GenerateStandardFeature`): spread capability Cp = required + CP_SPREAD x Rnd; off-centre room = 1 - required/Cp (fraction of half the band). A score from `FeatureOffsetScore` picks how much of the room is used and on which side: same-size diameters in one op share OFFSET_SHARE_TOOL of it (same tool), other machined features share OFFSET_SHARE_OP with their op; bores get -SAFE_SIDE_BIAS (undersize), outside diameters (OD_NAME_PIECES) +SAFE_SIDE_BIAS; cast and form features use their own score. Feature Cpk = Cp x (1 - offset), capped at required + CPK_SPREAD by moving further off centre. The old mean-variation prompt is gone; concentricity axes keep a fixed CONC_AXIS_SHIFT (0.4).
- Cast features: only TMH rows containing "6F100 CAST" (18 rows). Depend on die number (0..99) only; no machine/fixture/trend. CLH has no cast features measured.
- Temperature rows (TEMP_START/TEMP_END ending X/Y/Z/M): X/Y/Z are three sensors with fixed offsets, M = their mean, end = start + rise, AR(1) daily level, cosine daily cycle peaking 15:00, noisier on nights; stays within limits (nominal 20, +/-2).
- Check report sheet (19 columns): feature, type, nominal, limits, mean, std, min, max, Cpk, required Cpk, status, out of spec, run change, trend, F1/F2 means, F1-F2, "Finished in". LOW/out-of-spec cells red, header filters.

## Finishing-operation logic (latest work)
Each feature follows the machine+fixture of the operation that finishes it (`UseOperation`, `FinishingOpIndex`, `LowestIdOperation`, `TryReadHoleId`). Op index: 1 = last op, 2 = first upstream, 3 = second upstream.
- Hole/face IDs parsed from names (e.g. 1H1011, 2F100). Tables from the tool lists (project docs `tooling/Transmission_tool_lists.md`, `tooling/Clutch_tool_lists.md`): `TMH_OP20_IDS`, `TMH_OP10_IDS`, `CLH_OP10_IDS`. A name with several IDs follows the latest op. Cast features take precedence.
- Names with no ID (user-confirmed rules): datums **C, W, X** are finished in the last op (`LAST_OP_NAME_PIECES`); **MX, MY, MZ** are first-op datums on both products (`FIRST_OP_NAME_PIECES`: OP10 = index 3 on TMH, 2 on CLH). Last-op pieces are checked first (so `DATUM_W_TP_TO_MZ|MX|MY` is last op). IDs override name pieces.
- Mock result on the user's lists: TMH OP30 212 / OP20 47 / OP10 50 features; CLH OP20 399 / OP10 47 (before the MX/MY/MZ no-ID update).
- Still defaulting to last op: TMH 47.5 CB, rib and bore features; CLH datum letters L, R, Q, M, D, P, H, J, F, G, T, K. If any are machined in OP10, add them to the tables.

## Ideas offered, not started
Shared tool/datum wear, within-day warm-up, measurement noise, rare events, skewed one-sided form features (user said "not now"), temperature linkage.

## Known limitations
Untested in Excel; IDs only cover those in the supplied lists; linked-pair detection relies on exact name pieces; M-row temperature semantics assumed.

- Linked holes (Swan 2026-12-13, `PrepareTpLinks`, `SourceNormal`, `LinkIndex`, `HoleNoiseIndex`, `ToolTable`): each TP source and the part-to-part noise is mixed from shared random numbers keyed by face+op (TP_LINK_FACE), tools in that op (TP_LINK_TOOL, from `ToolTable`, generated from the CNC tool lists) and hole+op (the rest; hole = first ID in the name, or DATUM letter). Features of one hole use the tightest TP of that hole as their budget; looser ones accept any Cpk above the minimum. Tool-change days follow the first tool. Face is the number before H/F (`FaceOfHole`) until the hole chart is supplied.
