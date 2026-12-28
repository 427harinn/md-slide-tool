# Windows executable launcher verification plan

## Automated

- `dotnet publish launcher/<project>.csproj -c Release -r win-x64 --self-contained true` with single-file, native self-extraction, and trimming disabled; confirm output has one EXE and no required adjacent runtime files.
- Parse/build all launcher source; inspect `git diff --check`.
- Verify project discovery against `projects/*/deck.json` fixtures or existing deck metadata; confirm QMD/PPTX presence states and path handling.
- Verify PID/process identity matching and rejection of stale/reused PID metadata without killing a process.
- Verify exact server-script argument matching, selected repository root, listener ownership, shared start/stop mutex, confirmation gate, and management metadata retention when stop cannot be confirmed.
- Verify an unverified MCP response is shown separately from the selected repository's ready state and does not trigger automatic stop.
- Verify file-open exceptions are shown at the UI boundary; template creation remains successful when the subsequent open request fails.
- Verify editor/template/process launches use executable + argument arrays, not a shell-concatenated command.
- Run the existing focused launcher/template tests and the existing suite where environment permits; record pre-existing failures and skips separately.

## Windows manual gate

- Open EXE and confirm no Docker/MCP process starts; observe current state and refresh the deck list.
- Start once; confirm stage progress, responsive window, one managed server, and MCP initialize/serverInfo readiness. Click Start repeatedly while busy and confirm no duplicate.
- Copy `http://127.0.0.1:8765/mcp`; confirm copy is not described as an AI connection.
- Create a disposable template, confirm PowerPoint opens it; repeat its ID and confirm existing files are untouched. Remove only the disposable folder afterward.
- Open a real managed PPTX and edit its QMD through the configured editor under a Japanese/space-containing path. Confirm absent-file actions are disabled.
- Stop and confirm only the matching managed MCP process exits while Docker Desktop and unrelated listeners remain. Close/reopen the UI and confirm service persists and state is rediscovered.
- Exercise dependency missing, Docker timeout, occupied port, and MCP-unresponsive details where safe. Record an external AI 429 as an external-connectivity state, not a local service failure.
- Capture the real launcher window screenshot, EXE size, and cold-start duration.
