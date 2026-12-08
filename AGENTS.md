# zOfit QS Pro — Agent Instructions & Workflow Rules (AGENTS.md)

> Ecosystem: **zApp** (`zofit`) · Stack: `dotnet8-excel-vba` (`.NET 8 WinForms` + Pure-ASCII VBA `.xlam` + AutoCAD MCP Local TCP 9877)  
> Central Brain: `$HOME/.zapp-brain` (`INDEX_MOC.md`) · App Knowledge Capsule: `05-Apps-Knowledge/zofit/`

This file defines the mandatory operating protocol for all AI coding agents working on **zOfit QS Pro**.

## 1. Session Start (Cross-Machine Continuity & Drift Guard Protocol)
Whenever starting work or when the user instructs to read `memory.md` and continue development:
1. Check repository status & Drift Guard:
   - If not cloned yet: `git clone https://github.com/magicxlll/zOfit.git .`
   - If cloned: run `git fetch origin`, `git branch --show-current`, `git status --short`, `git rev-list --left-right --count origin/main...HEAD`, and `git pull origin main`.
2. Read project context in order:
   - `memory.md` (Current snapshot, ADRs, Traps, Session log)
   - `tasks/todo.md` (Active tasks)
   - `docs/LESSONS_LEARNED.md` & `docs/ARCHITECTURE_DECISIONS.md` (Recent lessons & ADRs)
   - `docs/spec.md` (Business and technical specifications)

## 2. Token-Efficient Knowledge Query (`zapp-brain`)
- **Do NOT** bulk-read raw Markdown files inside `$HOME/.zapp-brain`.
- When needing shared zApp ecosystem standards, cross-app lessons, or `zofit` reference cases, query with a strict token budget:
  ```sh
  zapp-brain query "<topic>" --budget 1500
  ```
- Only read a specific atomic note from the query output when needed:
  ```sh
  zapp-brain read <slug>
  ```

## 3. Session End, Auto-Learning & Auto-Backup Protocol
After every debug session, bug fix, feature addition, or before concluding a session:
1. Verify:
   - Run `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` (must pass 100%).
   - If release artifacts changed, run `build/build_release.ps1`.
2. Document & Auto-Sync to `zapp-brain`:
   - Update `memory.md` (Section 2 Snapshot & Section 6 Session Log) and `tasks/todo.md`.
   - Record new RCA & prevention rule in `docs/LESSONS_LEARNED.md` using numbered items (`N. **Title:** ...`). Tag reusable cross-app lessons with `[GLOBAL:security|uiux|audio|git|standard]` so they promote to `04-Lessons-Learned/`; leave `zOfit`-specific VBA/Excel/AutoCAD lessons untagged so they stay in `05-Apps-Knowledge/zofit/zofit-LESSONS.md`.
   - Record significant architectural decisions or patterns in `docs/ARCHITECTURE_DECISIONS.md` (`## ADR-NN:` or `### Case: ...`).
   - Sync lessons & cases into `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` without touching Git hooks or build pipelines:
     - Git Bash / macOS / Linux: `bash scripts/sync_to_brain.sh`
     - Windows PowerShell (use Git Bash, not WSL `bash`, or call CLI directly): `& "C:\Program Files\Git\bin\bash.exe" scripts/sync_to_brain.sh` or `zapp-brain harvest --app zofit --from-dir . --lessons-file docs/LESSONS_LEARNED.md --preserve-profile --push`
   - For recording a single lesson manually (with `--promote-global` when reusable across zApp projects, or `--case` for `zofit-CASES.md`):
     ```sh
     zapp-brain learn --app zofit --category <security|uiux|audio|git|standard> --promote-global --title "<Title>" --summary "<RCA & prevention rule>"
     ```
3. Auto-Backup to Git:
   - Run:
     ```powershell
     git status
     git add .
     git commit -m "<type>(<scope>): <clear description of changes>"
     git push origin main
     ```
   - Report commit status and brain sync status (`Git Sync:` and `Brain Sync:` lines) to the user.

## 4. Strict Project Constraints
- **Excel Output**: All generated formulas must be 100% native live Excel formulas (no dead numbers, no `LET`/`IFS`/`XLOOKUP`, no UDFs).
- **VBA Code**: Pure ASCII only (byte values $\le 127$).
- **Git File Limits**: Never commit files $> 100$ MB (`dist/setup/`, `dist/engine/`, `bin/`, `obj/`).
- **Offline / Privacy First**: AutoCAD MCP parser runs 100% locally via C# on port 9877. Zero cloud dependency.
- **Zero-PII & Non-Destructive Tooling**: Never commit tokens, private keys, or hardcoded local user paths into this repo or `zapp-brain`; never break existing Git hooks or `build/` scripts.
