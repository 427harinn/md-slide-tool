# md-slide-tool

## 初回利用（一般利用者向け）

通常利用は Release ZIP の `MdSlideTool.Launcher.exe` から始めます。最初の準備と日常の操作は[利用者ガイド](docs/USER_GUIDE.md)を参照してください。`cmd`、VS Code、`slidegen` CLI からの起動は開発者向けです。

1. md-slide-tool の同じ版の Release ZIP を展開します。EXE、`stop-managed-mcp.ps1`、`managed-mcp-identity.ps1` の3ファイルを同じ版の組として保持して使用してください。別の版の隣接スクリプトに差し替えたり、3ファイルの一部だけを取り出したりしないでください。
2. Docker Desktop、Python 3、Microsoft PowerPoint、利用する AI クライアントを用意します。テンプレートを作成する場合は Node.js 20 も必要です。
3. 展開先の `MdSlideTool.Launcher.exe` を起動し、［利用開始］を押します。初回は MCP 用 Python 環境と依存パッケージを準備するため数分かかることがあります。
4. 「選択した保存先で利用可能です」と表示されたら利用できます。［接続先をコピー］の URL を AI クライアントの MCP 設定へ登録し、接続を再読み込みしてください。外部 AI クライアントへの接続設定は別途必要です。

設定でリポジトリ保存先を選びます。異なる保存先または起動方法のサービスが応答している場合、ランチャーは一致未確認として表示し、自動停止しません。起動元の保存先を選ぶか、その管理元でサービスを停止してください。

## 開発者向け（ソースから起動）

Release ZIP を使わず、ソースを取得して開発する場合の手順です。

この入口では Git、Node.js 20、Python 3、Docker Desktop、VS Code、利用する AI クライアントが必要です。生成した PPTX を手直しする場合は Microsoft PowerPoint も用意してください。リポジトリの CLI とレンダリング開発向けの詳細は以下を参照してください。

## First run on Windows with a local AI

md-slide-tool's MCP server runs on this computer and asks Docker Desktop to render slides. Nothing starts when Windows or VS Code opens. Start it when you need it:

1. Install **Git**, **Node.js 20**, **Python 3**, **Docker Desktop**, **VS Code**, and your local AI client (for example, Codex). Clone the repository and install CLI dependencies:

   ```bash
   git clone https://github.com/427harinn/md-slide-tool.git
   cd md-slide-tool
   npm install
   ```

   The launcher creates `.venv-mcp/` and installs the MCP Python packages on first use; allow network access for that one-time package download.
2. Double-click `launch-md-slide-tool.cmd` in the repository. The PowerShell window shows whether Docker Desktop was already open, when Docker Engine is ready, and when the MCP server is listening. Keep the window open to read its status. Clicking again reuses the existing MCP server instead of starting a second one.
3. Add this local MCP endpoint to your AI client:

   ```toml
   [mcp_servers.md_slide_tool]
   url = "http://127.0.0.1:8765/mcp"
   ```

   For Codex CLI, the equivalent command is `codex mcp add md-slide-tool --url http://127.0.0.1:8765/mcp` ([Codex MCP setup](https://developers.openai.com/codex/mcp)). Restart Codex or refresh its MCP connections, then ask it to list tools again. The server uses Streamable HTTP and listens only on `127.0.0.1`; no public tunnel or API key is needed for local use.
4. Open the cloned repository as a **local folder** in VS Code (`File → Open Folder`). Do not use **Reopen in Container**. The QMD editor, VS Code tasks, and generated files stay on Windows; Docker runs the rendering tools in the background.
5. Ask the AI to call `templates_list` and `template_info` before creating a deck. If you create or add a template while the AI is open, refresh/reconnect MCP and ask it to list tools/templates again so its available context is current.

#### AI deck creation workflow

Follow the [AI deck workflow](docs/AI_DECK_WORKFLOW.md) for MCP call order and completion checks. Read the [slide design guide](docs/SLIDE_DESIGN_GUIDE.md) for design priorities, production patterns, and examples. In short: call `deck_render` once for a new deck with all slide content and `generation_mode='freeform'`; revise that same `deck_id` through `deck_update`, which saves QMD and regenerates. Use `slide-elements` for designed layouts and follow the requested presenter note scope; the default is notes on every page. For images, include the intended image element and planned filename in the initial QMD, then upload the PNG after `deck_render` returns a `deck_id` and call `deck_update` with the complete QMD before final review. Do not generate a separate PPTX or use computer-use / GUI operations. Before reporting completion, verify the saved QMD and inspect every `deck_preview` image; confirm presenter note coverage matches the requested scope (the default is every slide). After changing MCP tool descriptions, refresh or reconnect the connection and retrieve the tool list again.

The MCP server provides `get_creation_guide` to return the complete `docs/SLIDE_DESIGN_GUIDE.md` text to an AI client. Other tools cover `templates_list`, `template_info`, `deck_render`, `deck_update`, `deck_get_qmd`, `deck_preview`, `decks_list`, `deck_slots`, `deck_fill_images`, `deck_upload_image`, and `deck_import_freeform_edits`.

Common first-run issues:

- **Docker Engine timeout:** open Docker Desktop and wait until it reports that the engine is running, then click the launcher again. If the message mentions access denied, run Docker Desktop under the same Windows account and check that the account can use Docker.
- **Python or dependency error:** install Python 3 from python.org with the Python launcher enabled. If pip cannot download packages, restore network access and click the launcher again. Logs are under `%LOCALAPPDATA%\md-slide-tool\launcher\`.
- **Port 8765 is already in use:** the launcher reuses a listener only when the MCP endpoint responds. If another app owns that port, close it and retry.
- **MCP tools do not appear:** confirm the launcher says the server is ready, check the URL ends with `/mcp`, and restart or refresh the AI client's MCP connection.

The launcher only runs when clicked. It starts Docker Desktop when needed and does not register a startup task or expose the MCP endpoint to the internet. Remote access through a tunnel is not configured by this repository. The first Docker image build can take several minutes.

#### Windows desktop launcher (.exe)

`launcher/MdSlideTool.Launcher` is a .NET 10 WinForms launcher for Windows x64. It starts nothing when opened; click **利用開始** to run the existing `launch-md-slide-tool.ps1` flow. A release ZIP must keep the EXE, `stop-managed-mcp.ps1`, and `managed-mcp-identity.ps1` together from the same source version. The stop script loads the identity helper beside itself, so all three files are required even for its check-only operation. The repository, Docker Desktop, Python 3, Node.js for template creation, and the desired AI client remain separate dependencies. The launcher does not install software or configure an AI client. Closing the window leaves the MCP service running; **停止** is enabled only when saved process identity, repository root, executable, server script, and listener all match this repository. Docker Desktop is left running.

Build the self-contained single-file executable with the .NET 10 SDK:

```powershell
.\launcher\build.ps1
```

The executable is written to `launcher/MdSlideTool.Launcher/bin/Release/net10.0-windows/win-x64/publish/`. Do not commit the published executable. For use, keep the executable with this repository (the launcher discovers the repository above its own folder), or choose the repository in **設定**. The local service URL is `http://127.0.0.1:8765/mcp`; copy it in the app and configure/reconnect it in the AI client separately.

### Create a starter MCP template

After `npm install`, create a safe lowercase template ID from the editable starter sample:

```bash
npm run start -- template new product_blue
```

This creates `mcp/templates/product_blue/template.pptx` and `mcp/templates/product_blue/style.css`. The PPTX contains six editable sample slides for the workflow, title and body appearance, shape and color materials, two page ideas, and shared rules. Use the yellow notes to edit the materials and page ideas you want to keep. Set title positions and colors in the slide master when you want them consistent; using the master is optional. Delete the explanatory notes and the first slide's instructions before saving. Delete the second slide if you do not need it; if you do not use the master, keep a page whose appearance you want the AI to reference.

Complete folders appear automatically in the MCP `templates_list` tool; refresh the AI client's MCP connection and ask it to list templates again.

In VS Code, open the repository locally and run **Tasks: Run Task → Slidegen Template New** to create a template and open its `template.pptx` in Windows PowerPoint. The direct `slidegen template new <id>` CLI command keeps its existing create-only behavior.

Quarto ベースの Markdown / スライド / ドキュメントプロジェクトを、テンプレートから生成するためのツールです。

主な入口は `slidegen` CLI です。現在の実装では、テンプレートから `projects/` 配下に Quarto プロジェクトを作成し、PPTX 向け QMD をレンダリングするための補助コマンドを提供しています。

## できること / できないこと

現在できること:

- `templates/` 配下のテンプレートからプロジェクトを作成する
- `pptx` / `docx` / `html` テンプレートを使って `.qmd` を生成する
- テンプレート内の `{{TITLE}}` をプロジェクト名で置き換える
- `.qmd` 以外のテンプレート補助ファイルを生成先へコピーする
- PPTX 向け QMD を `slidegen render` でレンダリングする
- PPTX 向け QMD の `##` 見出しに不足する `slide-id` を付与し、`schemaVersion: 2` と空の `elements` を持つ `<stem>.assets.json` を保存する
- Docker 環境で Quarto、Pandoc、Chrome Headless Shell、Python ベースの PPTX 後処理を使う

現在できないこと:

- `pdf` テンプレートからのプロジェクト生成
- `docx` / `html` / `pdf` の `slidegen render` による CLI レンダリング
- `slidegen preview`

## ディレクトリ構成

```text
.
├── cli/                  # slidegen CLI
├── completions/          # shell completion
├── scripts/              # レンダリング・補助スクリプト
├── templates/            # 出力形式ごとのテンプレート
│   ├── docx/
│   ├── html/
│   └── pptx/
└── projects/             # 生成済みまたはサンプルプロジェクト
```

## セットアップ

CLI の利用には Node.js 20 系と npm を推奨します。

```bash
npm install
```

ヘルプを確認します。

```bash
npm run start -- --help
```

## クイックスタート

このリポジトリ内では、主に次の形で `slidegen` を実行します。

```bash
npm run start -- <command>
```

例:

```bash
npm run start -- list-templates
npm run start -- new monthly-report --type pptx
```

Windows で QMD を編集・再生成する場合は、ローカル VS Code の **Build and Open PowerPoint** task を使います。`slidegen render` はCLI利用者向けの低レベル入口です。

直接実行することもできます。

```bash
node cli/slidegen.js list-templates
node cli/slidegen.js new report --type docx
```

`npm link` した場合は、`slidegen` コマンドとして実行できます。

```bash
npm link
slidegen list-templates
slidegen new demo --type pptx
```

## コマンド一覧

現在の CLI コマンドは次の 3 つです。

- `slidegen list-templates`
- `slidegen new`
- `slidegen render`

```bash
slidegen --help
slidegen new --help
slidegen render --help
```

### slidegen list-templates

利用可能なテンプレートを `templates/` 配下から走査して表示します。

```bash
slidegen list-templates
```

現在のテンプレート:

- `docx/template`
- `html/template`
- `pptx/template`
- `pptx/self_introduction`

### slidegen new

テンプレートから新しいプロジェクトを `projects/<project-name>/` 配下に作成します。

```bash
slidegen new <project-name> --type <type> [--template <template>]
```

例:

```bash
slidegen new sample --type pptx
slidegen new selfintroduction --type pptx --template self_introduction
slidegen new report --type docx
slidegen new webdoc --type html
```

`--type` は必須です。現在使える値は、実体として `templates/` に存在する次の 3 つです。

- `pptx`
- `docx`
- `html`

`--template` は省略可能で、未指定時は `template` が使われます。

たとえば次のコマンド:

```bash
slidegen new meeting --type pptx
```

は `templates/pptx/template/` を元に、次のような構成を作ります。

```text
projects/meeting/
├── README.md
├── img/
├── meeting_pptx.qmd
└── template.pptx
```

`slidegen new` が行うこと:

1. `templates/<type>/<template>/` を探す
2. 生成先として `projects/<project-name>/` と `img/` を作る
3. テンプレート内の唯一の `.qmd` を `<project-name>_<type>.qmd` として生成する
4. `.qmd` 内の `{{TITLE}}` をプロジェクト名に置き換える
5. `.qmd` 以外のテンプレートファイルをそのままコピーする
6. 最後に `code <qmd-file>` で VS Code を開こうとする

補足:

- `code` コマンドが使えない環境では、自動オープンだけ失敗する可能性があります。
- 生成先の `.qmd` がすでに存在する場合は、上書きせず終了します。
- テンプレートディレクトリ内の `.qmd` は 1 ファイルだけである必要があります。

### slidegen render

PPTX 向け QMD をレンダリングするための正式な CLI 入口です。

```bash
slidegen render <file.qmd>
slidegen render projects/selfintroduction/selfintroduction_pptx.qmd
```

現時点で `slidegen render` の正式対象は PPTX 向け QMD です。`docx` / `html` / `pdf` の CLI レンダリングは未対応です。

#### PPTX 画像

MCP の AI 制作用 QMD では画像位置を slot として記述します。単独行の Markdown 画像 `![caption](path)` は現在の PPTX render では配置されず、警告が出ます。元の QMD からその行は削除されないため、slot を使う形に直して再生成してください。slot の書き方と assets の形式は [PPTX image placement](docs/image-placement.md) を参照してください。

`slidegen render` は CLI の低レベル入口で、内部では `scripts/render-current.sh` を呼び出します。Windows での通常利用手順は「Windows のローカル VS Code 手順」を参照してください。

Advanced:

```bash
bash scripts/render-current.sh projects/selfintroduction/selfintroduction_pptx.qmd
```

内部では主に次の処理を行います。

1. 入力 `.qmd` をレンダリング用の一時 `.render.qmd` に変換する
2. 不足IDをQMDへatomicに追加し、単独行のMarkdown画像について警告する
3. PPTX テンプレートがあれば `scripts/normalize-pptx-template.js` でレイアウト名を正規化する
4. `quarto render` を実行する
5. QuartoのスライドをQMDの各スライドに対応付けてstable IDを設定する
6. slide/pictureのstable IDをPPTXに設定し、`schemaVersion: 2`、空の `elements` を持つ `.assets.json` を保存する
7. 成功後に一時ファイルを削除する

`slidegen render` の低レベル経路を直接実行する場合は Bash、Quarto、Node.js、Python 3、`python-pptx`、Pillow などが必要です。Windows の通常利用では、以下の VS Code タスクを使って依存ツールを Docker 内で実行してください。

テンプレートの保存先は用途ごとに分かれています。MCP の AI 制作で使うテンプレートは `mcp/templates/<id>/`、`slidegen` CLI で使う形式別テンプレートは `templates/pptx/<id>/`（ほかに `templates/docx/` と `templates/html/`）です。片方へ追加したテンプレートはもう片方には自動登録されません。

## Windows のローカル VS Code 手順

リポジトリは VS Code で通常のローカルフォルダとして開きます。QMD の編集は Windows 上で行います。Ctrl+S は保存だけを行い、自動ビルドはしません。

1. `launch-md-slide-tool.cmd` をクリックして Docker Desktop とローカル MCP サーバーを起動します。既に起動していれば既存サーバーを再利用します。
2. QMD を編集して保存します。
3. VS Code で **Tasks: Run Task → Build and Open PowerPoint** を実行します。開いている `.qmd` をホストリポジトリからコンテナへマウントし、Docker イメージを更新して `slidegen render` と同じ M3 render entry を実行します。
4. 成功すると、生成された同名 `.pptx` が Microsoft PowerPoint で開きます。ビルドが失敗した場合はファイルを開きません。

プロジェクト作成は **Tasks: Run Task → Slidegen New**、MCP 用テンプレート作成と PowerPoint 起動は **Tasks: Run Task → Slidegen Template New** から行えます。テンプレート作成は既存 ID を上書きしません。タスクはローカル Windows workspace 用で、Dev Container からの起動は不要です。

VS Code 内 PPTX preview と保存時自動 build はありません。生成物の確認・編集には Windows PowerPoint を使います。MCP の `deck_preview` は MCP 管理のデッキ用で、`projects/` 内の任意 QMD を表示する VS Code preview ではありません。

## 対応状況

| 項目 | 現在の対応 |
| --- | --- |
| Project generation | `pptx` / `docx` / `html` |
| CLI render | PPTX 向け QMD のみ |
| `pdf` | テンプレート未同梱、現時点では未対応 |
| VS Code 内 PPTX preview | 不採用・削除済み |

## PPTX テンプレート正規化

PowerPoint テンプレートのスライドレイアウト名が日本語だと、Quarto / Pandoc 側で期待する英語名と一致せず、出力が崩れることがあります。

`scripts/normalize-pptx-template.js` は `.pptx` を zip として開き、代表的なレイアウト名を英語へ置換します。

例:

- `タイトル スライド` -> `Title Slide`
- `タイトルとコンテンツ` -> `Title and Content`
- `セクション見出し` -> `Section Header`
- `空白` -> `Blank`

PowerPoint テンプレート単体を正規化したい場合:

```bash
node scripts/normalize-pptx-template.js projects/selfintroduction/template.pptx
```

## Docker での直接利用

まずイメージをビルドします。

```bash
docker build -t md-slide-tool .
```

Docker image には主に次が含まれます。

- Quarto 1.9.36
- Chrome Headless Shell
- Pandoc
- OpenJDK 17
- Noto CJK fonts
- Python 3
- `python-pptx`
- Pillow

リポジトリを `/work` にマウントしてレンダリングします。

```bash
docker run --rm \
  -v "$(pwd):/work" \
  -w /work \
  md-slide-tool \
  npm run start -- render projects/selfintroduction/selfintroduction_pptx.qmd
```

VS Code タスクは同じ要領でリポジトリを `/work` にマウントし、render entry を実行します。手作業では上記の VS Code タスクを使ってください。

## Mermaid / Chrome Headless Shell

Docker 環境では Chrome Headless Shell が入っているため、Mermaid 入り QMD の PPTX レンダリングを扱えます。

確認用 fixture を使う場合:

```bash
docker run --rm \
  -v "$(pwd):/work" \
  -w /work \
  md-slide-tool \
  quarto render tests/fixtures/mermaid-pptx.qmd
```

ローカルで同等のレンダリングを行う場合は、Quarto や Chrome Headless Shell などを別途用意する必要があります。

## テンプレート追加方法

新しいテンプレートは `templates/<type>/<template-name>/` に配置します。

ルール:

- テンプレートディレクトリ内の `.qmd` は 1 ファイルだけ
- `.qmd` 以外のファイルはそのまま生成先プロジェクトへコピー
- デフォルトテンプレート名は `template`

例:

```text
templates/pptx/my_template/
├── my_template.qmd
└── template.pptx
```

## npm package に含まれるもの

`package.json` の `files` 設定により、npm package には主に次が含まれます。

- CLI
- templates
- scripts
- completions
- README.md
- package.json

`projects/` や生成済みの成果物は、配布対象ではありません。

## サンプル

既存のサンプルプロジェクト:

- `projects/sample`
- `projects/selfintroduction`

それぞれ `.qmd` と出力済みファイルの例が含まれています。

Waves Blue の [見本デッキ](mcp/templates/waves_blue/sample_template.pptx) は編集できる図形・文字・色の見本集です。複製して図形の色を差し替えると、新しいテンプレートとして使えます。

Company Blue の [見本デッキ](mcp/templates/company_blue/sample_template.pptx) では、表紙・本文・図形と色・共通ルールを確認できます。

## 既知の注意点

- `html/template/template.qmd` は `style.css` を参照していますが、現時点でテンプレート内に `style.css` は含まれていません。
- Dockerfile 内の Quarto インストールは 1.9.36 に固定されています。
- 単独行の Markdown 画像は PPTX render で未対応です。警告が出て元 QMD の行は残るため、画像は [slot 記法](docs/image-placement.md)で指定してください。

## Build and Open in Microsoft PowerPoint

Windows で QMD を保存し、**Tasks: Run Task → Build and Open PowerPoint** を選びます。QMD 編集と task runner はローカル VS Code、Quarto/Pandoc/render 処理は Docker、生成された PPTX の表示と編集は Windows PowerPoint が担います。保存時自動 build、VS Code 内 PPTX preview、PPTX 保存監視はありません。
