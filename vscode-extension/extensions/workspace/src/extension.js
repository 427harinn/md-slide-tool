import * as vscode from 'vscode';
import path from 'node:path';
import { spawn } from 'node:child_process';
import fs from 'node:fs/promises';
import { buildPptxForHost, mapContainerPathToHostPath } from './hostBridge.js';
import { createTemplateTask, getCreatedTemplateId } from './templateTask.js';

const BUILD_COMMAND = 'mdSlideTool.buildRemotePptx';
const MAP_FILE_COMMAND = 'mdSlideTool.mapWorkspaceFileToHostPath';
const OPEN_TEMPLATE_COMMAND = 'mdSlideTool.openTemplateInPowerPoint';

function runRender(qmdPath, workspacePath) {
  return new Promise((resolve, reject) => {
    const cliPath = path.posix.join(workspacePath, 'cli', 'slidegen.js');
    const child = spawn('node', [cliPath, 'render', qmdPath], { cwd: workspacePath, stdio: 'inherit' });
    child.once('error', reject);
    child.once('close', (code, signal) => {
      if (signal) reject(new Error(`PPTX build stopped by signal: ${signal}`));
      else if (code !== 0) reject(new Error(`PPTX build failed with exit code ${code ?? 1}.`));
      else resolve();
    });
  });
}

export function activate(context) {
  const output = vscode.window.createOutputChannel('md-slide-tool PowerPoint Build');
  context.subscriptions.push(output);
  context.subscriptions.push(vscode.commands.registerCommand(MAP_FILE_COMMAND, async (uriString) => {
    if (typeof uriString !== 'string') throw new Error('A workspace file URI is required.');
    const uri = vscode.Uri.parse(uriString);
    const workspace = vscode.workspace.getWorkspaceFolder(uri);
    if (!workspace || path.posix.extname(uri.path).toLowerCase() !== '.pptx') {
      throw new Error('Select a PPTX file inside the workspace.');
    }
    const filePath = path.posix.resolve(uri.path);
    const workspacePath = path.posix.resolve(workspace.uri.fsPath);
    const relativePath = path.posix.relative(workspacePath, filePath);
    if (relativePath === '..' || relativePath.startsWith('../') || path.posix.isAbsolute(relativePath)) {
      throw new Error('The PPTX file is outside the workspace.');
    }
    await fs.access(filePath);
    return { hostPath: mapContainerPathToHostPath(filePath, workspacePath, process.env.MD_SLIDE_TOOL_HOST_WORKSPACE) };
  }));
  context.subscriptions.push(vscode.tasks.registerTaskProvider('mdSlideToolTemplate', {
    provideTasks: () => [],
    resolveTask: (task) => task.scope && typeof task.scope !== 'number'
      ? createTemplateTask(vscode, task.scope, task.definition.templateId)
      : undefined,
  }));
  context.subscriptions.push(vscode.tasks.onDidEndTaskProcess(async (event) => {
    const { task } = event.execution;
    const templateId = getCreatedTemplateId(event);
    if (!templateId) return;
    const folder = task.scope;
    if (!folder || typeof folder === 'number') return;
    const templateUri = vscode.Uri.joinPath(folder.uri, 'mcp', 'templates', templateId, 'template.pptx');
    try {
      await fs.access(templateUri.fsPath);
      await vscode.commands.executeCommand(OPEN_TEMPLATE_COMMAND, templateUri.toString());
    } catch (error) {
      output.appendLine(`Template created, but PowerPoint could not be opened: ${error?.message ?? error}`);
      vscode.window.showWarningMessage(`Template created, but PowerPoint could not be opened: ${templateUri.fsPath}`);
    }
  }));
  context.subscriptions.push(vscode.commands.registerCommand(BUILD_COMMAND, async (qmdUriString) => {
    if (typeof qmdUriString !== 'string') throw new Error('The UI extension did not provide a QMD URI.');
    const qmdUri = vscode.Uri.parse(qmdUriString);
    const qmdPath = path.posix.resolve(qmdUri.path);
    const workspace = vscode.workspace.workspaceFolders?.find((folder) => {
      const folderPath = path.posix.resolve(folder.uri.fsPath);
      const relative = path.posix.relative(folderPath, qmdPath);
      return relative !== '..' && !relative.startsWith('../') && !path.posix.isAbsolute(relative);
    });
    if (!qmdPath.toLowerCase().endsWith('.qmd') || !workspace) {
      throw new Error('Select a QMD file inside the Dev Container workspace.');
    }

    try {
      const result = await buildPptxForHost({
        qmdPath,
        workspacePath: workspace.uri.fsPath,
        hostWorkspace: process.env.MD_SLIDE_TOOL_HOST_WORKSPACE,
        runBuild: (qmdPath) => runRender(qmdPath, workspace.uri.fsPath),
        outputExists: async (filePath) => fs.stat(filePath).then((stat) => stat.isFile(), () => false),
      });
      if (result.status === 'built-host-bridge-unavailable') {
        output.appendLine(`PPTX build succeeded: ${result.pptxPath}`);
        output.appendLine(`Host path mapping failed: ${result.error}`);
      }
      return result;
    } catch (error) {
      output.appendLine(error?.stack ?? String(error));
      throw error;
    }
  }));
}

export function deactivate() {}
