# Port Status

Tracking document for the RhinoGuire C# / WPF port. Updated at the start and end of each session.

## Work packages

| WP | Description | Owner | State | Branch | Open questions / Notes |
| --- | --- | --- | --- | --- | --- |
| **WP-0** | Bootstrap and spikes | Antigravity, finished by Claude | Done | `feat/csharp-plugin` | Gate 0 passed. Results, decisions and dev loop in `SPIKE.md` |
| **WP-1A** | Skin contract, shared controls, AAJ skin | Claude | Done (PR #9 merged) | `wp-1a-skin` | Gate 1A passed. `SlopeInput` follow-up (needs WP-1B, now merged) |
| **WP-1B** | Core logic and tests | Claude | Done (PR #8 merged) | `wp-1b-core` | 900 tests; golden data from the Python tools |
| **WP-1C** | Plugin shell, services, parity harness | Claude (background agent) | Done (PR #10 merged) | `wp-1c-shell` | 965 tests; goldens for all 8 tools; panel first-open size 360 × 480. Still to check in Aksel's own Rhino: `RGEmptyTool` opens at a usable size |
| **WP-1D** | White skin | — | Ready | — | Can start (Gate 1A passed) |
| **WP-2A** | Baquiano (pilot) | — | Ready | — | Can start; writes `RECIPE.md` |
| **WP-2B** | Terrain engine + Sebucan | — | Ready | — | Can start |
| **WP-2C** | Pregonero | — | Pending | — | Blocked by 2A |
| **WP-2D** | Arriero | — | Pending | — | Blocked by 2A |
| **WP-2E** | Chivito | — | Pending | — | Blocked by 2A |
| **WP-2F** | PadGrader, WayGrader, CutFillReport | — | Pending | — | Blocked by 2B |
| **WP-2G** | Trocha | — | Pending | — | Blocked by 2B |
| **WP-2H-1** | Lindero engine + Excel | — | Ready | — | Can start |
| **WP-2H-2** | Lindero UI | — | Pending | — | Blocked by 1A, 2H-1 |
| **WP-3A** | TerrainTools reliability | — | Pending | — | Blocked by Gate 2 & Aksel's repro list |
| **WP-3B** | Trocha finish | — | Pending | — | Blocked by Gate 2 |
| **WP-3C** | Lindero finish | — | Pending | — | Blocked by Gate 2 |
| **WP-4A** | Packaging | — | Pending | — | Blocked by Gate 3 |
| **WP-4B** | Documentation | — | Pending | — | Blocked by Gate 3 |
| **WP-4C** | Retire Python | — | Pending | — | Blocked by Gate 4 |

## Gates

- **Gate 0:** Passed 2026-11-25. Manual checks all succeeded; `net7.0-windows`, RhinoCommon floor 8.21 and on-demand loading accepted. Note: panels open small (follow-up in WP-1C and the tool WPs)
- **Gate 1A:** Passed 2026-11-27. 40 px controls, hard shadow on the primary button, all 31 proposed tokens accepted (`docs/port/gate-1a/README.md`)
- **Gate 1D:** Pending (White gallery)
- **Gate 2:** Pending (Tool smoke checklists on live models)
- **Gate 3:** Pending (Finished features & naming)
- **Gate 4:** Pending (Retire Python & merge to main)

## Next session

Phase 1 shell work is merged (2026-11-29). Start with: Aksel checks `RGEmptyTool` panel size in his own Rhino; then WP-2A (Baquiano pilot, writes `RECIPE.md`) and the `SlopeInput` follow-up. WP-1D, WP-2B and WP-2H-1 can run in parallel after the pilot's recipe exists.
