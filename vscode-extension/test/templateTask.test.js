import test from 'node:test';
import assert from 'node:assert/strict';
import { createTemplateTask, getCreatedTemplateId } from '../extensions/workspace/src/templateTask.js';

test('Slidegen Template New runs the existing CLI command in the selected workspace', () => {
  const calls = [];
  class ShellExecution { constructor(...args) { this.args = args; } }
  class Task { constructor(...args) { this.args = args; } }
  const vscode = { ShellExecution, Task };
  const folder = { uri: { fsPath: '/work/project' } };
  const task = createTemplateTask(vscode, folder, 'fresh_blue');
  assert.deepEqual(task.args[0], { type: 'mdSlideToolTemplate', templateId: 'fresh_blue' });
  assert.equal(task.args[2], 'Slidegen Template New');
  assert.deepEqual(task.args[4].args, ['slidegen', ['template', 'new', 'fresh_blue'], { cwd: '/work/project' }]);
});

test('only a successful template creation task triggers the open step', () => {
  const event = { execution: { task: { definition: { type: 'mdSlideToolTemplate', templateId: 'fresh_blue' } } }, exitCode: 0 };
  assert.equal(getCreatedTemplateId(event), 'fresh_blue');
  assert.equal(getCreatedTemplateId({ ...event, exitCode: 1 }), undefined);
  assert.equal(getCreatedTemplateId({ ...event, execution: { task: { definition: { type: 'shell', templateId: 'fresh_blue' } } } }), undefined);
  assert.equal(getCreatedTemplateId({ ...event, execution: { task: { definition: { type: 'mdSlideToolTemplate', templateId: '../other' } } } }), undefined);
});
