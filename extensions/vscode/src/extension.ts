import * as vscode from "vscode";
import * as fs from "node:fs/promises";
import * as path from "node:path";

type OpenDocumentState = { relativePath: string; isDirty: boolean; updatedAt: string };
type ImportPrompt = { pptxFileName: string; requestId: string; requestedAt: string };
type ProjectState = {
  projectDir: string;
  timer: NodeJS.Timeout;
  watchers: vscode.FileSystemWatcher[];
  statusItem: vscode.StatusBarItem;
  promptBusy: boolean;
};

const states = new Map<string, ProjectState>();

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
    if (!open || open.isDirty) return;
    let diskText: string;
    try {
      diskText = await fs.readFile(filePath, "utf8");
    } catch {
      return;
    }
    if (diskText === open.getText()) return;
    if (vscode.window.activeTextEditor?.document.uri.toString() === open.uri.toString()) {
      await vscode.commands.executeCommand("workbench.action.files.revert");
      return;
    }
  }
}

async function updateStatus(projectDir: string): Promise<void> {
  const statusPath = path.join(stateDirectory(projectDir), "sync-state.json");
  try {
    const parsed: unknown = JSON.parse(await fs.readFile(statusPath, "utf8"));
    const judgment = parsed && typeof parsed === "object" ? (parsed as { judgment?: unknown }).judgment : undefined;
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

function configureProject(projectDir: string, context: vscode.ExtensionContext): void {
  if (states.has(projectDir)) return;
  const base = vscode.Uri.file(projectDir);
  const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/import-prompt.json"));
  const syncWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(base, ".md-slide-tool/sync-state.json"));
  const item = vscode.window.createStatusBarItem(vscode.StatusBarAlignment.Left, 20);
  item.text = "$(sync) md-slide: waiting";
  item.tooltip = `${path.basename(projectDir)} — md-slide synchronization state`;
  item.show();
  context.subscriptions.push(item);
  const state: ProjectState = {
    projectDir,
    timer: setInterval(() => {
      void writeState(projectDir);
      void handlePrompt(projectDir);
      void updateStatus(projectDir);
    }, 5000),
    watchers: [watcher, syncWatcher],
    statusItem: item,
    promptBusy: false,
  };
  states.set(projectDir, state);
  watcher.onDidCreate(() => { void handlePrompt(projectDir); });
  watcher.onDidChange(() => { void handlePrompt(projectDir); });
  syncWatcher.onDidCreate(() => { void updateStatus(projectDir); });
  syncWatcher.onDidChange(() => { void updateStatus(projectDir); });
  void writeState(projectDir);
  void updateStatus(projectDir);
  void handlePrompt(projectDir);
}

function refreshOpenProjects(context: vscode.ExtensionContext): void {
  const projectDirs = new Set(qmdDocuments().map(document => path.dirname(document.uri.fsPath)));
  for (const projectDir of projectDirs) configureProject(projectDir, context);
  for (const [projectDir, state] of states) {
    void writeState(projectDir);
    if (!projectDirs.has(projectDir)) {
      clearInterval(state.timer);
      state.watchers.forEach(item => item.dispose());
      state.statusItem.dispose();
      states.delete(projectDir);
    }
  }
}

export function activate(context: vscode.ExtensionContext): void {
  refreshOpenProjects(context);
  context.subscriptions.push(
    vscode.workspace.onDidOpenTextDocument(() => refreshOpenProjects(context)),
    vscode.workspace.onDidCloseTextDocument(() => refreshOpenProjects(context)),
    vscode.workspace.onDidChangeTextDocument(() => refreshOpenProjects(context)),
    vscode.workspace.onDidSaveTextDocument(() => refreshOpenProjects(context)),
  );
  context.subscriptions.push({ dispose: () => {
    for (const state of states.values()) {
      clearInterval(state.timer);
      state.watchers.forEach(item => item.dispose());
    }
    states.clear();
  } });
}

export function deactivate(): void {
  for (const state of states.values()) {
    clearInterval(state.timer);
    state.watchers.forEach(item => item.dispose());
  }
  states.clear();
}
