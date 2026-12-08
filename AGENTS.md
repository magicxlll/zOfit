# zOfit QS Pro — Agent Instructions & Workflow Rules (AGENTS.md)

> Ecosystem: **zApp** (`zofit`) · Stack: `dotnet8-excel-vba` (`.NET 8 WinForms` + Pure-ASCII VBA `.xlam` + AutoCAD MCP Local TCP 9877)  
> Central Brain: `$HOME/.zapp-brain` (`INDEX_MOC.md`) · App Knowledge Capsule: `05-Apps-Knowledge/zofit/`

This file defines the mandatory operating protocol for all AI coding agents working on **zOfit QS Pro**.

## 1. Session Start (`"đọc memory dự án và ..."` & Drift Guard Protocol)
Whenever starting work or when the user instructs `"đọc memory dự án và <yêu cầu>"` (or to read `PROJECT_MEMORY.md` / `memory.md` and continue development):
1. Check repository status & Drift Guard:
   - If not cloned yet: `git clone https://github.com/magicxlll/zOfit.git .`
   - If cloned: run `git fetch origin`, `git branch --show-current`, `git status --short`, `git rev-list --left-right --count origin/main...HEAD`, and `git pull origin main`.
2. Read project context in order:
   - [`PROJECT_MEMORY.md`](PROJECT_MEMORY.md) (Tier 1 Working Memory — read 100% in one turn, `<= 32 KB / 320 lines`; refer to [`memory.md`](memory.md) only if backward-compatible context is needed)
   - [`tasks/todo.md`](tasks/todo.md) (Active tasks)
   - [`docs/LESSONS_LEARNED.md`](docs/LESSONS_LEARNED.md) & [`docs/ARCHITECTURE_DECISIONS.md`](docs/ARCHITECTURE_DECISIONS.md) (when deep RCA/ADR context is needed)
   - [`docs/spec.md`](docs/spec.md) (Business and technical specifications when touching QS / BIM / CAD / Rebar)

## 2. Token-Efficient Knowledge Query (`graphify` + `zapp-brain`)
- **Local codebase (`graphify`):** Before grepping or reading multiple raw files, query the local knowledge graph (`graphify-out/graph.json`):
  ```sh
  graphify query "<question>" --budget 1500
  ```
- **Ecosystem standards (`zapp-brain`):** **Do NOT** bulk-read raw Markdown files inside `$HOME/.zapp-brain`. Query shared zApp standards, cross-app lessons, or `zofit` cases on demand:
  ```sh
  zapp-brain query "<topic>" --budget 1500
  ```
  Open a single note only when needed: `zapp-brain read <slug>`.

## 3. 3-Tier Memory Architecture & Session Context Guard
- **Tier 0 (`AGENTS.md`)**: This file (`<= 18 KB / 200 lines`).
- **Tier 1 (`PROJECT_MEMORY.md`)**: `<= 32 KB / 320 lines`, max **5 `BƯỚC`** in Section III and **15 hot lessons** in Section IV; rotate older detail to [`docs/project_memory_full.md`](docs/project_memory_full.md) & [`docs/LESSONS_LEARNED.md`](docs/LESSONS_LEARNED.md). Keep [`memory.md`](memory.md) synced for legacy continuity.
- **Session Context Guard:** Watch session context budget — at **Yellow Threshold (`~120k–150k tokens` / `~12–15` heavy turns)** suggest `/compact`; at **Red Threshold (`~200k–250k tokens`)** finalize Memory + Graphify + `sync_to_brain.sh` + `git push` and hand over cleanly.
- Always run `python scripts/check_memory_health.py` after updating Tier 0/1/2 memory files.

## 4. Session End, Auto-Learning & Auto-Backup Protocol
After every debug session, bug fix, feature addition, or before concluding a session:
1. Verify:
   - Run `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` (must pass 100%).
   - Run `python scripts/check_memory_health.py` (must pass with 0 errors).
   - Refresh Graphify (`graphify-out/` is gitignored):
     - Git Bash / macOS / Linux: `bash scripts/update_knowledge_graph.sh --incremental`
     - Windows PowerShell: `& "C:\Program Files\Git\bin\bash.exe" scripts/update_knowledge_graph.sh --incremental`
   - If release artifacts changed, run `build/build_release.ps1`.
2. Document & Auto-Sync to `zapp-brain`:
   - Update [`PROJECT_MEMORY.md`](PROJECT_MEMORY.md), [`memory.md`](memory.md) (Section 2 Snapshot & Section 6 Session Log), and [`tasks/todo.md`](tasks/todo.md).
   - Record new RCA & prevention rule in [`docs/LESSONS_LEARNED.md`](docs/LESSONS_LEARNED.md) (`N. **Title:** ...`). Tag reusable cross-app lessons with `[GLOBAL:security|uiux|audio|git|standard]` so they promote to `04-Lessons-Learned/`; leave `zOfit`-specific VBA/Excel/AutoCAD lessons untagged for `05-Apps-Knowledge/zofit/zofit-LESSONS.md`.
   - Record significant architectural decisions or patterns in [`docs/ARCHITECTURE_DECISIONS.md`](docs/ARCHITECTURE_DECISIONS.md) (`## ADR-NN:` or `### Case: ...`).
   - Sync into `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` without touching Git hooks or build pipelines:
     - Git Bash / macOS / Linux: `bash scripts/sync_to_brain.sh`
     - Windows PowerShell: `& "C:\Program Files\Git\bin\bash.exe" scripts/sync_to_brain.sh` or `zapp-brain harvest --app zofit --from-dir . --lessons-file docs/LESSONS_LEARNED.md --preserve-profile --push`
   - For single-item manual recording (`--promote-global` when reusable, `--case` for `zofit-CASES.md`):
     ```sh
     zapp-brain learn --app zofit --category <security|uiux|audio|git|standard> --promote-global --title "<Title>" --summary "<RCA & prevention rule>"
     ```
3. Auto-Backup to Git:
   - Run `git status`, `git add .`, `git commit -m "<type>(<scope>): <clear description>"`, and `git push origin main`.
   - Report commit status and brain sync status (`Git Sync:` and `Brain Sync:` lines) to the user.

## 5. Strict Project Constraints
- **Excel Output**: All generated formulas must be 100% native live Excel formulas (no dead numbers, no `LET`/`IFS`/`XLOOKUP`, no UDFs).
- **VBA Code**: Pure ASCII only (byte values `<= 127`).
- **Git File Limits**: Never commit files `> 100 MB` (`dist/setup/`, `dist/engine/`, `bin/`, `obj/`) or `graphify-out/`.
- **Offline / Privacy First**: AutoCAD MCP parser runs 100% locally via C# on port 9877. Zero cloud dependency.
- **Zero-PII & Non-Destructive Tooling**: Never commit tokens, private keys, or hardcoded local user paths into this repo or `zapp-brain`; never run `zapp-init` over this existing project and never break existing Git hooks or `build/` scripts.
