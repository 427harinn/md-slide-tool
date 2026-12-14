# Local Windows VS Code workflow

## Acceptance criteria

- **AC-LOCAL-01:** `.vscode/tasks.json` exposes template creation and QMD build from a normal local Windows workspace using built-in task/input types; task definitions contain no `/work` or Dev Containers task dependency.
- **AC-LOCAL-02:** `Slidegen Template New` creates the requested MCP template without overwriting existing folders and opens the created `template.pptx` in Windows PowerPoint.
- **AC-LOCAL-03:** `Build and Open PowerPoint` renders the active saved QMD in Docker using the existing M3 render entry and opens the matching host `.pptx` only after successful generation.
- **AC-LOCAL-04:** MCP rendering uses Docker directly and does not require Dev Containers CLI, the VS Code Dev Containers extension, or opening the repository in a container.
- **AC-LOCAL-05:** README documents opening the local folder, starting the launcher, QMD save/build/open steps, and the absence of save-triggered builds or VS Code PPTX preview. Existing templates and DOCX behavior remain intact.

## Verification plan

- Parse `.vscode/tasks.json`; verify all task types and inputs are built-in and no task references `/work`, Bash, `shellCommand.execute`, or the extension task provider.
- Run the template helper with a safe test ID and verify creation happens before PowerPoint open. Repeat with the same ID and verify the existing template remains unchanged and PowerPoint does not open.
- Test the QMD render helper's path validation, Docker command arguments for a path containing spaces/Japanese, error handling, and open-only-after-success behavior.
- Test MCP container command construction for repository, projects, and external deck mounts. Confirm it uses `docker build` / `docker run` and never invokes Dev Containers CLI.
- Run the focused MCP server tests, relevant template/task tests, `npm test`, Python compile, and `git diff --check`. Record skips and blockers accurately.
- On Windows, open the repository as a local folder, check the Run Task list, create a test-only template and see PowerPoint open, then render a QMD and see its PowerPoint open. Remove only the newly created test fixture after verification; do not touch existing templates.

## Manual workflow inventory

| Action | Local Windows workflow |
| --- | --- |
| Create project from template | VS Code built-in `Slidegen New` task |
| Create MCP template | Built-in `Slidegen Template New` PowerShell task; opens template in host PowerPoint |
| Edit QMD | Local VS Code editor; Ctrl+S saves only |
| Build QMD | Built-in `Build and Open PowerPoint` task; Docker runs M3 render entry |
| Inspect/edit result | Host Microsoft PowerPoint |
| VS Code PPTX preview | Not provided; use PowerPoint |

## Execution record (2026-12-14)

- Based on PR #67's local PowerShell template task. PR #68's MCP guidance is not included.
- `tests.test_template_new`: 6/6 PASS after `npm ci`.
- Docker image build: PASS. The render helper successfully rendered a copy of the existing PPTX QMD template from `projects/local workflow検証/localworkflowcheck.qmd` and opened `localworkflowcheck.pptx`; the PowerPoint window inventory showed `localworkflowcheck.pptx - PowerPoint`.
- An intentionally HTML-only test QMD failed at the render stage and did not open PowerPoint, confirming failure does not launch a stale/absent output.
- Docker `tests.test_mcp_server`: 48/48 PASS, including Docker run/mount construction and existing MCP behavior. VS Code extension tests: 23/23 PASS. PowerShell 5.1 parser, Python compile, task JSON parse, and `git diff --check`: PASS.
- `npm test`: blocked before the extension stage by `ValueError: source code string cannot contain null bytes` while importing unchanged base file `tests/test_m7_generate.py`.
- **HUMAN_REQUIRED:** VS Code was not running and computer-use did not allow opening it, so the Run Task picker and actual template task -> PowerPoint launch were not observed. The render helper itself and PowerPoint open were observed. PowerPoint currently locks the generated test deck, so `projects/local workflow検証/` remains as a test artifact until the deck is closed; remove that folder after closing it.
- PR #68 remains separate. This branch is based on `codex/template-task-shell` (PR #67); keep the AI deck creation guidance from #68 when it is merged, as README edits touch nearby first-run instructions.
