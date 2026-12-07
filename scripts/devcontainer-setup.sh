#!/usr/bin/env bash
set -euo pipefail

cd /work

npm install
npm link

vscode_extension="/work/extensions/vscode/md-slide-sync-0.2.5.vsix"
if [[ -f "$vscode_extension" ]]; then
  if ! code --install-extension "$vscode_extension"; then
    printf 'Warning: VS Code extension installation failed: %s\n' "$vscode_extension" >&2
  fi
fi

completion_line='source /work/completions/slidegen.bash'
if ! grep -qxF "$completion_line" "$HOME/.bashrc"; then
  printf '\n%s\n' "$completion_line" >> "$HOME/.bashrc"
fi
