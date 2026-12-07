# md-slide Sync for VS Code

This local extension reports open QMD editor state to the md-slide-tool watcher and asks before importing PowerPoint changes into an open QMD.

Build and install the local package:

```sh
npm install
npm run check
npx @vscode/vsce package
code --install-extension md-slide-sync-0.2.4.vsix
```

The extension activates when a workspace contains a `.qmd` file. For each open QMD, runtime messages are exchanged through `.md-slide-tool/` in that QMD's parent project directory.
