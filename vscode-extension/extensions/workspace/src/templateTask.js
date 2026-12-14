export function createTemplateTask(vscode, folder, templateId) {
  const definition = { type: 'mdSlideToolTemplate', templateId };
  const execution = new vscode.ShellExecution('slidegen', ['template', 'new', definition.templateId], { cwd: folder.uri.fsPath });
  return new vscode.Task(definition, folder, 'Slidegen Template New', 'md-slide-tool', execution, []);
}

export function getCreatedTemplateId(event) {
  const { task } = event.execution;
  const templateId = task.definition?.templateId;
  if (task.definition?.type !== 'mdSlideToolTemplate' || event.exitCode !== 0 || !/^[a-z][a-z0-9_-]{0,62}$/.test(templateId ?? '')) return undefined;
  return templateId;
}
