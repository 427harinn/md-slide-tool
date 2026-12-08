import * as vscode from "vscode";
import * as crypto from "node:crypto";
import * as fs from "node:fs/promises";
import * as path from "node:path";
import { consumeStatusEvents } from "./statusLog";
import { TerminalPollBursts } from "./terminalPoll";
import {
  BufferDiffRecord, claimConflictNotification, ConflictRecord, createBufferDiffTextEdits,
  dirtyQmdPromptAction, DIRTY_QMD_COMPARE_LABEL, DIRTY_QMD_LATER_LABEL, DIRTY_QMD_SAVE_LABEL,
  createBufferDiffApplied, editorRefreshAction, isConflictNotificationChoice, shownConflictIdsForSession,
  parseBufferDiff, parseConflict, scheduleConflictEditorRefresh,
  shouldOpenBufferDiff, shouldPromptForDirtyQmd, unavailableConflictMessage, writeBufferDiffApplied,
  writeConflictResolution, writeWholeConflictResolution, writeVscodeBuffer,
} from "./conflict";

type OpenDocumentState = { relativePath: string; isDirty: boolean; updatedAt: string };
type ImportPrompt = { pptxFileName: string; requestId: string; requestedAt: string };
type ProjectState = {
  projectDir: string;
  timer: NodeJS.Timeout;
  terminalTimer?: NodeJS.Timeout;
  watchers: vscode.FileSystemWatcher[];
  statusItem: vscode.StatusBarItem;
  promptBusy: boolean;
  conflictBusy: boolean;
  bufferPromptBusy: boolean;
  terminalSeq?: number;
  bufferDiffId?: string;
  bufferDiffPanel?: vscode.WebviewPanel;
  blockedPromptFingerprint?: string;
};

const states = new Map<string, ProjectState>();
const terminalUpdateQueues = new Map<string, Promise<void>>();
const terminalPollBursts = new TerminalPollBursts();

class StatusPseudoTerminal implements vscode.Pseudoterminal {
  private readonly writeEmitter = new vscode.EventEmitter<string>();
  readonly onDidWrite = this.writeEmitter.event;

  open(): void { this.writeEmitter.fire("md-slide-tool 状態ターミナル\r\n"); }
  close(): void { this.writeEmitter.dispose(); }
  writeLine(line: string): void { this.writeEmitter.fire(`${line}\r\n`); }
}

let statusPty: StatusPseudoTerminal | undefined;
let statusTerminal: vscode.Terminal | undefined;

function ensureStatusTerminal(show = false): StatusPseudoTerminal {
  if (!statusTerminal) {
    statusPty = new StatusPseudoTerminal();
    statusTerminal = vscode.window.createTerminal({ name: "md-slide-tool", pty: statusPty });
  }
  if (show) statusTerminal.show(true);
  return statusPty!;
}

function startTerminalPolling(state: ProjectState): void {
  if (state.terminalTimer) return;
  state.terminalTimer = setInterval(() => { void updateTerminalLog(state.projectDir); }, 1000);
}

function stopTerminalPolling(state: ProjectState): void {
  if (state.terminalTimer) clearInterval(state.terminalTimer);
  state.terminalTimer = undefined;
  terminalPollBursts.stop(state.projectDir);
}

function stopAllTerminalPolling(): void {
  for (const state of states.values()) stopTerminalPolling(state);
  terminalPollBursts.stopAll();
}

async function readAndUpdateTerminalLog(projectDir: string): Promise<void> {
  const state = states.get(projectDir);
  if (!state) return;
  try {
    const contents = await fs.readFile(path.join(stateDirectory(projectDir), "status-events.jsonl"), "utf8");
    const consumed = consumeStatusEvents(contents, state.terminalSeq, path.basename(projectDir));
    for (const row of consumed.rows) ensureStatusTerminal().writeLine(row);
    state.terminalSeq = consumed.lastSeq;
  } catch (error) {
    if (state.terminalSeq === undefined && (error as NodeJS.ErrnoException).code === "ENOENT") {
      state.terminalSeq = 0;
    }
  }
}

function updateTerminalLog(projectDir: string): Promise<void> {
  const previous = terminalUpdateQueues.get(projectDir) ?? Promise.resolve();
  const task = previous.then(() => readAndUpdateTerminalLog(projectDir));
  let queued: Promise<void>;
  queued = task.catch(error => {
    console.warn("md-slide: could not update status terminal", error);
  }).finally(() => {
    if (terminalUpdateQueues.get(projectDir) === queued) terminalUpdateQueues.delete(projectDir);
  });
  terminalUpdateQueues.set(projectDir, queued);
  return queued;
}

function stateDirectory(projectDir: string): string {
  return path.join(projectDir, ".md-slide-tool");
}

function timestamp(): string { return new Date().toISOString(); }

function qmdDocuments(projectDir?: string): vscode.TextDocument[] {
  return vscode.workspace.textDocuments.filter(document => document.uri.scheme === "file"
    && path.extname(document.uri.fsPath).toLowerCase() === ".qmd"
    && (!projectDir || path.dirname(document.uri.fsPath) === projectDir));
}

async function writeState(projectDir: string): Promise<void> {
  const documents: OpenDocumentState[] = qmdDocuments(projectDir).map(document => ({
    relativePath: path.basename(document.uri.fsPath),
    isDirty: document.isDirty,
    updatedAt: timestamp(),
  }));
  const directory = stateDirectory(projectDir);
  const destination = path.join(directory, "vscode-state.json");
  const temporary = path.join(directory, `.vscode-state-${process.pid}-${Date.now()}.tmp`);
  try {
    await fs.mkdir(directory, { recursive: true });
    await fs.writeFile(temporary, `${JSON.stringify({ documents })}\n`, "utf8");
    await fs.rename(temporary, destination);
  } catch (error) {
    console.warn("md-slide: could not update VS Code state", error);
    await fs.rm(temporary, { force: true }).catch(() => undefined);
  }
}

function locateDocument(projectDir: string, pptxFileName: string): vscode.TextDocument | undefined {
  const expectedPath = path.join(projectDir,
    `${path.basename(pptxFileName, path.extname(pptxFileName))}.qmd`);
  return qmdDocuments(projectDir).find(document => path.resolve(document.uri.fsPath) === path.resolve(expectedPath));
}

async function handlePrompt(projectDir: string): Promise<void> {
  const state = states.get(projectDir);
  if (state?.promptBusy) return;
  if (state) state.promptBusy = true;
  try {
    await handlePromptInner(projectDir);
  } finally {
    if (state) state.promptBusy = false;
  }
}

async function handlePromptInner(projectDir: string): Promise<void> {
  const promptPath = path.join(stateDirectory(projectDir), "import-prompt.json");
  let prompt: ImportPrompt;
  try {
    const parsed: unknown = JSON.parse(await fs.readFile(promptPath, "utf8"));
    if (!parsed || typeof parsed !== "object") throw new Error("invalid prompt");
    const value = parsed as Partial<ImportPrompt>;
    if (typeof value.pptxFileName !== "string" || typeof value.requestId !== "string"
      || typeof value.requestedAt !== "string") throw new Error("invalid prompt fields");
    prompt = value as ImportPrompt;
    await fs.unlink(promptPath); // Consume before showing, including dismiss/close.
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") console.warn("md-slide: invalid import prompt", error);
    return;
  }

  const document = locateDocument(projectDir, prompt.pptxFileName);
  const answer = await vscode.window.showWarningMessage(
    `'${prompt.pptxFileName}' は PowerPoint 側で変更されています。QMD を保存して、変更を取り込みますか？`,
    "取り込む", "後で",
  );
  if (answer !== "取り込む" || !document || !vscode.workspace.textDocuments.some(
    openDocument => openDocument.uri.toString() === document.uri.toString())) return;
  if (document.isDirty && !(await document.save())) return;

  const approval = {
    pptxFileName: prompt.pptxFileName,
    promptRequestId: prompt.requestId,
    approvedAt: timestamp(),
  };
  const directory = stateDirectory(projectDir);
  const destination = path.join(directory, "import-approved.json");
  const temporary = path.join(directory, `.import-approved-${process.pid}-${Date.now()}.tmp`);
  try {
    await fs.mkdir(directory, { recursive: true });
    await fs.writeFile(temporary, `${JSON.stringify(approval)}\n`, "utf8");
    await fs.rename(temporary, destination);
  } catch (error) {
    console.warn("md-slide: could not approve import", error);
    await fs.rm(temporary, { force: true }).catch(() => undefined);
    return;
  }
  scheduleEditorRefresh(document);
}

async function scheduleEditorRefresh(document: vscode.TextDocument): Promise<void> {
  const filePath = document.uri.fsPath;
  for (let attempt = 0; attempt < 60; attempt += 1) {
    await new Promise(resolve => setTimeout(resolve, 1000));
    const open = vscode.workspace.textDocuments.find(
      candidate => candidate.uri.toString() === document.uri.toString());
    if (!open) return;
    let diskText: string;
    try {
      diskText = await fs.readFile(filePath, "utf8");
    } catch {
      return;
    }
    const action = editorRefreshAction(
      true, open.isDirty, open.getText(), diskText, attempt + 1,
    );
    if (action === "stop") return;
    if (action === "revert") {
      await vscode.commands.executeCommand("workbench.action.files.revert", open.uri);
      return;
    }
  }
}

async function handleDirtyQmdPrompt(projectDir: string, context: vscode.ExtensionContext,
  fingerprint: string, relativePath: string): Promise<void> {
  const state = states.get(projectDir);
  if (!state || state.bufferPromptBusy) return;
  const key = `bufferDiffPrompt:${projectDir}`;
  const previous = context.globalState.get<string>(key);
  if (!shouldPromptForDirtyQmd(fingerprint, previous)) return;
  state.bufferPromptBusy = true;
  await context.globalState.update(key, fingerprint);
  try {
    const answer = await vscode.window.showWarningMessage(
      "PowerPoint が保存されました。まず QMD を保存しますか？",
      DIRTY_QMD_SAVE_LABEL, DIRTY_QMD_COMPARE_LABEL, DIRTY_QMD_LATER_LABEL,
    );
    const action = dirtyQmdPromptAction(answer);
    const document = locateDocument(projectDir, `${path.basename(relativePath, ".qmd")}.pptx`);
    if (action === "save") {
      if (document?.isDirty) await document.save();
    } else if (action === "compare") {
      if (document?.isDirty) {
        await writeVscodeBuffer(stateDirectory(projectDir), relativePath, document.getText(), fingerprint, timestamp());
      }
    }
  } catch (error) {
    console.warn("md-slide: could not handle dirty QMD comparison prompt", error);
  } finally {
    state.bufferPromptBusy = false;
  }
}

async function updateStatus(projectDir: string, context: vscode.ExtensionContext): Promise<void> {
  const statusPath = path.join(stateDirectory(projectDir), "sync-state.json");
  try {
    const parsed: unknown = JSON.parse(await fs.readFile(statusPath, "utf8"));
    const value = parsed && typeof parsed === "object" ? parsed as {
      judgment?: unknown; blockedReason?: unknown; pptxFingerprint?: unknown; relativePath?: unknown;
    } : {};
    const judgment = value.judgment;
    if (judgment === "pptx_changed" && value.blockedReason === "qmd_dirty"
      && typeof value.pptxFingerprint === "string" && typeof value.relativePath === "string") {
      await handleDirtyQmdPrompt(projectDir, context, value.pptxFingerprint, value.relativePath);
    } else {
      const state = states.get(projectDir);
      if (state) state.blockedPromptFingerprint = undefined;
      await context.globalState.update(`bufferDiffPrompt:${projectDir}`, undefined);
      disposeBufferDiffPanel(projectDir);
    }
    if (typeof judgment === "string") {
      const state = states.get(projectDir);
      if (state) {
        state.statusItem.text = `$(sync) md-slide: ${judgment}`;
        state.statusItem.tooltip = `${path.basename(projectDir)} — md-slide: ${judgment}`;
        state.statusItem.show();
      }
    }
  } catch { /* Keep the last state while the watcher is not running. */ }
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>"']/g, character => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;",
  }[character] as string));
}

function conflictHtml(conflict: ConflictRecord, title = "競合の差分"): string {
  const nonce = crypto.randomBytes(18).toString("base64");
  const cards = conflict.slides.map(slide => {
    const qmd = slide.qmdText.length ? slide.qmdText.join("\n") : "（スライドなし）";
    const pptx = slide.pptxText.length ? slide.pptxText.join("\n") : "（スライドなし）";
    const imageNote = slide.kind === "image" || slide.kind === "both"
      ? '<p class="image-diff">画像が違います</p>' : "";
    return `<section class="slide" data-slide-id="${escapeHtml(slide.slideId)}">
      <h2>${escapeHtml(slide.heading || "見出しなし")}</h2>
      <p class="slide-id">${escapeHtml(slide.slideId)}</p>${imageNote}
      <div class="sides"><article><h3>QMD（現在）</h3><pre>${escapeHtml(qmd)}</pre></article>
      <article><h3>PPTX（試行取り込み）</h3><pre>${escapeHtml(pptx)}</pre></article></div>
      <fieldset><legend>このスライドで採用する内容</legend>
        <label><input type="radio" name="${escapeHtml(slide.slideId)}" value="qmd" checked> QMD を採用する</label>
        <label><input type="radio" name="${escapeHtml(slide.slideId)}" value="pptx"> PPTX を採用する</label>
        <label><input type="radio" name="${escapeHtml(slide.slideId)}" value="merged"> 結合する</label>
        <div class="merged-editor" hidden><label>結合案を編集
          <textarea class="merged-text">${escapeHtml(slide.mergedText ?? slide.qmdText.join("\n"))}</textarea></label>
          <p class="marker-warning" hidden>未解決マーカー（&lt;&lt;&lt;&lt;&lt;&lt;&lt; / &gt;&gt;&gt;&gt;&gt;&gt;&gt;）を削除してください。</p>
        </div>
      </fieldset></section>`;
  }).join("\n");
  const noDiff = conflict.slides.length === 0
    ? `<p class="conflict-reason">${escapeHtml(unavailableConflictMessage(conflict))}</p>` : "";
  return `<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8">
    <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'nonce-${nonce}'; script-src 'nonce-${nonce}';">
    <meta name="viewport" content="width=device-width, initial-scale=1.0"><style nonce="${nonce}">
      body{font-family:var(--vscode-font-family);color:var(--vscode-foreground);padding:1rem}
      .slide{border:1px solid var(--vscode-panel-border);padding:1rem;margin:1rem 0}
      .slide-id{opacity:.7;font-size:.85em}.sides{display:grid;grid-template-columns:1fr 1fr;gap:1rem}
      pre{white-space:pre-wrap;overflow-wrap:anywhere;background:var(--vscode-textCodeBlock-background);padding:.8rem;min-height:2rem}
      fieldset{display:flex;gap:1.5rem;flex-wrap:wrap;border:0;padding:1rem 0 0}
      .merged-editor{flex-basis:100%}.merged-text{box-sizing:border-box;width:100%;min-height:12rem;font:inherit}
      .marker-warning{color:var(--vscode-editorError-foreground)}
      .image-diff{font-weight:600;color:var(--vscode-editorWarning-foreground)}
      .conflict-reason{white-space:pre-wrap;border-left:3px solid var(--vscode-editorError-foreground);padding:.75rem;background:var(--vscode-textCodeBlock-background)}
      button{padding:.5rem 1rem}.actions{position:sticky;bottom:0;background:var(--vscode-editor-background);padding:1rem 0}
    </style></head><body><h1>${escapeHtml(title)}</h1>
    <p>${conflict.slides.length
      ? "QMD を基準に表示しています。各スライドで採用方法を選び、結合案は必要に応じて編集してください。"
      : "スライド単位の差分を作れないため、失敗理由を表示しています。"}</p>${noDiff}${cards}
    <div class="actions">${conflict.slides.length
      ? '<button id="apply">解決を適用</button>'
      : '<button id="applyQmd">QMD を正として再生成</button>'}
    <span id="status" role="status"></span></div><script nonce="${nonce}">
      const vscode = acquireVsCodeApi();
      const apply = document.getElementById('apply');
      const refresh = (slide) => {
        const merged = slide.querySelector('input[value="merged"]:checked');
        const editor = slide.querySelector('.merged-editor');
        const warning = slide.querySelector('.marker-warning');
        const text = slide.querySelector('.merged-text').value;
        const hasMarker = text.split(/\\r?\\n/).some(line => /^(<<<<<<<|>>>>>>>)/.test(line));
        editor.hidden = !merged;
        warning.hidden = !merged || !hasMarker;
        if (merged && hasMarker) apply.disabled = true;
        else apply.disabled = [...document.querySelectorAll('.slide')].some(item => {
          const selected = item.querySelector('input[value="merged"]:checked');
          const value = item.querySelector('.merged-text').value;
          return selected && value.split(/\\r?\\n/).some(line => /^(<<<<<<<|>>>>>>>)/.test(line));
        });
      };
      document.querySelectorAll('.slide').forEach(slide => {
        slide.querySelectorAll('input[type="radio"]').forEach(input => input.addEventListener('change', () => refresh(slide)));
        slide.querySelector('.merged-text').addEventListener('input', () => refresh(slide));
        refresh(slide);
      });
      if (apply) apply.addEventListener('click', () => {
        const choices = {};
        const mergedTexts = {};
        document.querySelectorAll('.slide').forEach(slide => {
          const selected = slide.querySelector('input:checked');
          if (selected) {
            choices[slide.dataset.slideId] = selected.value;
            if (selected.value === 'merged') mergedTexts[slide.dataset.slideId] = slide.querySelector('.merged-text').value;
          }
        });
        vscode.postMessage({ type: 'apply', choices, mergedTexts });
        document.getElementById('status').textContent = '解決を送信しました';
      });
      const applyQmd = document.getElementById('applyQmd');
      if (applyQmd) applyQmd.addEventListener('click', () => {
        vscode.postMessage({ type: 'applyWholeQmd' });
        document.getElementById('status').textContent = 'QMD 基準の再生成を送信しました';
      });
    </script></body></html>`;
}

function openConflictPanel(projectDir: string, fileName: string, conflict: ConflictRecord,
  context: vscode.ExtensionContext, bufferDiff?: BufferDiffRecord): vscode.WebviewPanel {
  const panel = vscode.window.createWebviewPanel(
    "mdSlideConflict", `競合: ${fileName}`, vscode.ViewColumn.Active,
    { enableScripts: true, localResourceRoots: [] },
  );
  panel.webview.html = conflictHtml(conflict,
    bufferDiff ? "未保存 QMD と PowerPoint の差分" : "競合の差分");
  panel.webview.onDidReceiveMessage(async message => {
    if (!message || (message.type !== "apply" && message.type !== "applyWholeQmd")) return;
    try {
      if (bufferDiff) {
        if (message.type !== "apply" || !message.choices || typeof message.choices !== "object") return;
        await applyBufferDiff(projectDir, bufferDiff, message.choices as Record<string, "qmd" | "pptx">);
      } else {
        if (message.type === "applyWholeQmd") {
          await writeWholeConflictResolution(stateDirectory(projectDir), conflict);
        } else {
          if (!message.choices || typeof message.choices !== "object") return;
          await writeConflictResolution(stateDirectory(projectDir), conflict,
            message.choices as Record<string, "qmd" | "pptx" | "merged">,
            (message.mergedTexts && typeof message.mergedTexts === "object"
              ? message.mergedTexts : {}) as Record<string, string>);
        }
      }
      panel.dispose();
      if (bufferDiff) {
        void vscode.window.showInformationMessage("選択した差分を QMD の未保存バッファへ反映しました。内容を確認して QMD を保存してください。");
      } else {
        const document = qmdDocuments(projectDir).find(candidate =>
          path.basename(candidate.uri.fsPath) === fileName);
        scheduleConflictEditorRefresh(document, target => { void scheduleEditorRefresh(target); });
        void vscode.window.showInformationMessage(`'${fileName}' の競合解決を watcher に送りました。`);
      }
    } catch (error) {
      void vscode.window.showErrorMessage(`競合解決を書き込めませんでした: ${String(error)}`);
    }
  }, undefined, context.subscriptions);
  return panel;
}

async function applyBufferDiff(projectDir: string, diff: BufferDiffRecord,
  choices: Record<string, "qmd" | "pptx">): Promise<void> {
  const document = qmdDocuments(projectDir).find(candidate =>
    path.basename(candidate.uri.fsPath) === diff.relativePath);
  if (!document || !document.isDirty) throw new Error("比較対象の QMD が開いていないか、未保存状態ではありません");
  const bufferText = document.getText();
  if (crypto.createHash("sha256").update(bufferText, "utf8").digest("hex") !== diff.bufferHash) {
    throw new Error("QMD バッファが比較時から変更されています。再度差分を作成してください");
  }
  const textEdits = createBufferDiffTextEdits(bufferText, diff, choices);
  const edit = new vscode.WorkspaceEdit();
  for (const textEdit of textEdits) {
    edit.replace(document.uri,
      new vscode.Range(document.positionAt(textEdit.start), document.positionAt(textEdit.end)),
      textEdit.text);
  }
  if (!(await vscode.workspace.applyEdit(edit))) throw new Error("QMD バッファを更新できませんでした");
  if (!document.isDirty) throw new Error("QMD の変更が未保存状態になりませんでした");
  await writeBufferDiffApplied(stateDirectory(projectDir), createBufferDiffApplied(diff, choices));
}

async function handleBufferDiff(projectDir: string, context: vscode.ExtensionContext): Promise<void> {
  const state = states.get(projectDir);
  if (!state) return;
  try {
    const diff = parseBufferDiff(await fs.readFile(path.join(stateDirectory(projectDir), "buffer-diff.json"), "utf8"));
    let syncState: { blockedReason?: unknown; pptxFingerprint?: unknown } = {};
    try {
      syncState = JSON.parse(await fs.readFile(path.join(stateDirectory(projectDir), "sync-state.json"), "utf8"));
    } catch { /* An absent state means the watcher has not confirmed this diff. */ }
    const hasAppliedEpisode = await Promise.all([
      "buffer-diff-applied.json", "buffer-diff-episode.json",
    ].map(name => fs.access(path.join(stateDirectory(projectDir), name))
      .then(() => true, () => false)));
    if (!shouldOpenBufferDiff(syncState.blockedReason, syncState.pptxFingerprint,
      diff.pptxFingerprint, hasAppliedEpisode.some(Boolean))) {
      disposeBufferDiffPanel(projectDir);
      return;
    }
    if (state.bufferDiffId === diff.diffId) return;
    state.bufferDiffId = diff.diffId;
    const conflict: ConflictRecord = {
      conflictId: diff.diffId, detectedAt: diff.detectedAt, slides: diff.slides,
    };
    state.bufferDiffPanel?.dispose();
    state.bufferDiffPanel = openConflictPanel(projectDir, diff.relativePath, conflict, context, diff);
    state.bufferDiffPanel.onDidDispose(() => {
      if (state.bufferDiffPanel?.title === `競合: ${diff.relativePath}`) state.bufferDiffPanel = undefined;
    });
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") {
      console.warn("md-slide: could not open buffer diff", error);
    }
  }
}

function disposeBufferDiffPanel(projectDir: string): void {
  const state = states.get(projectDir);
  if (!state) return;
  state.bufferDiffPanel?.dispose();
  state.bufferDiffPanel = undefined;
  state.bufferDiffId = undefined;
}

function invalidateBufferDiff(projectDir: string): void {
  disposeBufferDiffPanel(projectDir);
}

async function handleConflict(projectDir: string, context: vscode.ExtensionContext): Promise<void> {
  const state = states.get(projectDir);
  if (!state || state.conflictBusy) return;
  state.conflictBusy = true;
  try {
    let conflict: ConflictRecord;
    try {
      conflict = parseConflict(await fs.readFile(
        path.join(stateDirectory(projectDir), "conflict.json"), "utf8",
      ));
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") {
        console.warn("md-slide: invalid conflict record", error);
      }
      return;
    }
    // Ignore the old "notified" cache: it was written before the user made a
    // choice, so its IDs may describe toasts that were never seen.
    const storedIds = context.globalState.get<unknown>("acknowledgedConflictIds", []);
    const ids = Array.isArray(storedIds) ? storedIds.filter((id): id is string => typeof id === "string") : [];
    if (!claimConflictNotification(conflict.conflictId, ids, shownConflictIdsForSession(projectDir))) return;
    // Suppress duplicate watcher events only for this extension-host session.
    // Persist an acknowledgement only after an explicit button choice.
    const fileName = path.basename(qmdDocuments(projectDir)[0]?.uri.fsPath ?? projectDir);
    const answer = await vscode.window.showWarningMessage(
      `'${fileName}' に競合があります。差分を確認して解決しますか？`, "差分を見る", "後で",
    );
    if (isConflictNotificationChoice(answer)) {
      await context.globalState.update("acknowledgedConflictIds", [...ids, conflict.conflictId].slice(-100));
    }
    if (answer === "差分を見る") openConflictPanel(projectDir, fileName, conflict, context);
  } catch (error) {
    console.warn("md-slide: could not handle conflict notification", error);
  } finally {
    if (state) state.conflictBusy = false;
  }
}

async function openConflictForProject(projectDir: string, context: vscode.ExtensionContext): Promise<void> {
  try {
    const conflict = parseConflict(await fs.readFile(
      path.join(stateDirectory(projectDir), "conflict.json"), "utf8",
    ));
    const fileName = path.basename(qmdDocuments(projectDir)[0]?.uri.fsPath ?? projectDir);
    openConflictPanel(projectDir, fileName, conflict, context);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") {
      console.warn("md-slide: could not open conflict record", error);
    }
  }
}

function configureProject(projectDir: string, context: vscode.ExtensionContext): void {
  if (states.has(projectDir)) return;
  const base = vscode.Uri.file(projectDir);
  const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/import-prompt.json"));
  const syncWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/sync-state.json"));
  const conflictWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/conflict.json"));
  const reopenWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/reopen-request.json"));
  const statusEventsWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/status-events.jsonl"));
  const bufferDiffWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/buffer-diff.json"));
  const item = vscode.window.createStatusBarItem(vscode.StatusBarAlignment.Left, 20);
  item.text = "$(sync) md-slide: waiting";
  item.tooltip = `${path.basename(projectDir)} — md-slide synchronization state`;
  item.command = {
    command: "md-slide.openConflict",
    title: "Open md-slide conflict",
    arguments: [projectDir],
  };
  item.show();
  context.subscriptions.push(item);
  const state: ProjectState = {
    projectDir,
    timer: setInterval(() => {
      void writeState(projectDir);
      void handlePrompt(projectDir);
      void handleConflict(projectDir, context);
      void updateStatus(projectDir, context);
      void handleBufferDiff(projectDir, context);
    }, 5000),
    terminalTimer: undefined,
    watchers: [watcher, syncWatcher, conflictWatcher, reopenWatcher, statusEventsWatcher, bufferDiffWatcher],
    statusItem: item,
    promptBusy: false,
    conflictBusy: false,
    bufferPromptBusy: false,
  };
  states.set(projectDir, state);
  startTerminalPolling(state);
  watcher.onDidCreate(() => { void handlePrompt(projectDir); });
  watcher.onDidChange(() => { void handlePrompt(projectDir); });
  conflictWatcher.onDidCreate(() => { void handleConflict(projectDir, context); });
  conflictWatcher.onDidChange(() => { void handleConflict(projectDir, context); });
  syncWatcher.onDidCreate(() => { void updateStatus(projectDir, context); });
  syncWatcher.onDidChange(() => { void updateStatus(projectDir, context); });
  syncWatcher.onDidCreate(() => { void updateTerminalLog(projectDir); });
  syncWatcher.onDidChange(() => { void updateTerminalLog(projectDir); });
  conflictWatcher.onDidCreate(() => { void updateTerminalLog(projectDir); });
  conflictWatcher.onDidChange(() => { void updateTerminalLog(projectDir); });
  conflictWatcher.onDidDelete(() => { void updateTerminalLog(projectDir); });
  reopenWatcher.onDidCreate(() => { void updateTerminalLog(projectDir); });
  reopenWatcher.onDidChange(() => { void updateTerminalLog(projectDir); });
  reopenWatcher.onDidDelete(() => { void updateTerminalLog(projectDir); });
  statusEventsWatcher.onDidCreate(() => { void updateTerminalLog(projectDir); });
  statusEventsWatcher.onDidChange(() => { void updateTerminalLog(projectDir); });
  bufferDiffWatcher.onDidCreate(() => { void handleBufferDiff(projectDir, context); });
  bufferDiffWatcher.onDidChange(() => { void handleBufferDiff(projectDir, context); });
  bufferDiffWatcher.onDidDelete(() => invalidateBufferDiff(projectDir));
  void writeState(projectDir);
  void updateStatus(projectDir, context);
  void updateTerminalLog(projectDir);
  void handlePrompt(projectDir);
  void handleBufferDiff(projectDir, context);
}

function refreshOpenProjects(context: vscode.ExtensionContext): void {
  const projectDirs = new Set(qmdDocuments().map(document => path.dirname(document.uri.fsPath)));
  for (const projectDir of projectDirs) configureProject(projectDir, context);
  for (const [projectDir, state] of states) {
    void writeState(projectDir);
    if (!projectDirs.has(projectDir)) {
      clearInterval(state.timer);
      stopTerminalPolling(state);
      state.watchers.forEach(item => item.dispose());
      state.statusItem.dispose();
      states.delete(projectDir);
    }
  }
}

export function activate(context: vscode.ExtensionContext): void {
  ensureStatusTerminal(true);
  context.subscriptions.push({ dispose: () => {
    stopAllTerminalPolling();
    statusTerminal?.dispose();
    statusTerminal = undefined;
    statusPty = undefined;
  } });
  context.subscriptions.push(vscode.window.onDidCloseTerminal(closed => {
    if (closed === statusTerminal) {
      stopAllTerminalPolling();
      statusTerminal = undefined;
      statusPty = undefined;
    }
  }));
  context.subscriptions.push(vscode.commands.registerCommand("md-slide.showTerminal", () => {
    const pty = ensureStatusTerminal(true);
    for (const state of states.values()) {
      startTerminalPolling(state);
      void updateTerminalLog(state.projectDir);
    }
    return pty;
  }));
  context.subscriptions.push(vscode.commands.registerCommand(
    "md-slide.openConflict",
    (projectDir: unknown) => {
      if (typeof projectDir === "string") return openConflictForProject(projectDir, context);
    },
  ));
  refreshOpenProjects(context);
  context.subscriptions.push(
    vscode.workspace.onDidOpenTextDocument(() => refreshOpenProjects(context)),
    vscode.workspace.onDidCloseTextDocument(() => refreshOpenProjects(context)),
    vscode.workspace.onDidChangeTextDocument(() => refreshOpenProjects(context)),
    vscode.workspace.onDidSaveTextDocument(document => {
      refreshOpenProjects(context);
      if (document.uri.scheme !== "file"
        || path.extname(document.uri.fsPath).toLowerCase() !== ".qmd") return;
      const projectDir = path.dirname(document.uri.fsPath);
      if (!states.has(projectDir)) return;
      void updateTerminalLog(projectDir);
      terminalPollBursts.startOrExtend(projectDir, () => { void updateTerminalLog(projectDir); });
    }),
  );
  context.subscriptions.push({ dispose: () => {
    for (const state of states.values()) {
      clearInterval(state.timer);
      stopTerminalPolling(state);
      state.watchers.forEach(item => item.dispose());
    }
    states.clear();
  } });
}

export function deactivate(): void {
  for (const state of states.values()) {
    clearInterval(state.timer);
    stopTerminalPolling(state);
    state.watchers.forEach(item => item.dispose());
  }
  states.clear();
}
