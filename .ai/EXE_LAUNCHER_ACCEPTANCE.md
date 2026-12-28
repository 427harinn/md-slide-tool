# Windows executable launcher acceptance criteria

Scope: the Windows x64 .NET 10 WinForms launcher requested for `codex/exe-launcher`.

- EXE-01: Opening the launcher only reads service state and project files. Docker and MCP start only after the user clicks Start. Start is single-flight and readiness requires a matching MCP initialize response.
- EXE-02: Start reuses `launch-md-slide-tool.ps1`. Stop targets only a service verified against launcher management metadata and process identity, and never stops Docker Desktop or an unrelated listener. Closing the window leaves services running.
- EXE-03: Managed deck rows come from `projects/*/deck.json`, with separate QMD/PPTX existence and disabled actions for absent files. Open/edit actions pass file paths as distinct arguments. Editor choice is a selected executable path.
- EXE-04: Template creation reuses `slidegen template new`, rejects an existing ID, and distinguishes creation failure from PowerPoint-open failure.
- EXE-05: Settings and diagnostics live under `%LOCALAPPDATA%\md-slide-tool\launcher`. Japanese status and recovery guidance separate local service readiness from external AI connectivity. Logs contain no credentials or deck contents.
- EXE-06: Publish uses .NET 10, win-x64, self-contained single-file, no trimming, and native library self-extraction. Commit source/build instructions only; do not commit EXE/PDB.
- EXE-07: Existing cmd/ps1, CLI, MCP, render, and DOCX behavior remain intact. Record Windows GUI evidence and measured EXE size/startup time; report anything that cannot be verified as HUMAN_REQUIRED.
