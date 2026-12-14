# md-slide-tool

## First run on Windows with a local AI

md-slide-tool's MCP server runs on this computer and asks Docker Desktop to render slides. Nothing starts when Windows or VS Code opens. Start it when you need it:

1. Install **Git**, **Node.js 20**, **Python 3**, **Docker Desktop**, **VS Code with the Dev Containers extension**, and your local AI client (for example, Codex). Clone the repository and install CLI dependencies:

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
4. Ask the AI to call `templates_list` and `template_info` before creating a deck. If you create or add a template while the AI is open, refresh/reconnect MCP and ask it to list tools/templates again so its available context is current.

#### AI deck creation workflow

- Create and render decks from QMD with `deck_render`; do not generate a separate PPTX directly.
- If the first call creates only a starter deck or placeholder slide, write the complete slide content with `deck_update`. This saves the QMD and renders the updated deck.
- Before reporting completion, read the saved QMD with `deck_get_qmd` (or an equivalent read tool) and confirm that the intended slides are present. Do not report completion while only a placeholder slide remains.
- After changing MCP tool descriptions, refresh or reconnect the MCP connection and retrieve the tool list again so the AI reads the updated descriptions.

Common first-run issues:

- **Docker Engine timeout:** open Docker Desktop and wait until it reports that the engine is running, then click the launcher again. If the message mentions access denied, run Docker Desktop under the same Windows account and check that the account can use Docker.
- **Python or dependency error:** install Python 3 from python.org with the Python launcher enabled. If pip cannot download packages, restore network access and click the launcher again. Logs are under `%LOCALAPPDATA%\md-slide-tool\launcher\`.
- **Port 8765 is already in use:** the launcher reuses a listener only when the MCP endpoint responds. If another app owns that port, close it and retry.
- **MCP tools do not appear:** confirm the launcher says the server is ready, check the URL ends with `/mcp`, and restart or refresh the AI client's MCP connection.

The launcher only runs when clicked. It does not register a startup task or expose the MCP endpoint to the internet. Remote access through a tunnel is not configured by this repository. The Dev Container used for rendering starts when the AI first calls a render tool; the first image build can take several minutes.

### Create a starter MCP template

After `npm install`, create a safe lowercase template ID from the four-slide Waves Blue example:

```bash
npm run start -- template new product_blue
```

This creates `mcp/templates/product_blue/template.pptx` and `mcp/templates/product_blue/style.css`. Edit the sample slides and their colors as the starting point for a new design. Complete folders appear automatically in the MCP `templates_list` tool; refresh the AI client's MCP connection and ask it to list templates again.

In VS Code, run **Tasks: Run Task → Slidegen Template New** to create a template and open its `template.pptx` in the host PowerPoint. The direct `slidegen template new <id>` CLI command keeps its existing create-only behavior.

Quarto ベースの Markdown / スライド / ドキュメントプロジェクトを、テンプレートから生成するためのツールです。

主な入口は `slidegen` CLI です。現在の実装では、テンプレートから `projects/` 配下に Quarto プロジェクトを作成し、PPTX 向け QMD をレンダリングするための補助コマンドを提供しています。

## できること / できないこと

現在できること:

- `templates/` 配下のテンプレートからプロジェクトを作成する
- `pptx` / `docx` / `html` テンプレートを使って `.qmd` を生成する
- テンプレート内の `{{TITLE}}` をプロジェクト名で置き換える
- `.qmd` 以外のテンプレート補助ファイルを生成先へコピーする
- PPTX 向け QMD を `slidegen render` でレンダリングする
- PPTX 向け QMDに不足する `slide-id` / `element-id` を付与し、画像配置を `<stem>.assets.json` に保存・再利用する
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
npm run start -- render projects/monthly-report/monthly-report_pptx.qmd
```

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

#### PPTX 画像自動配置

PPTX レンダリングでは、各 `##` 見出しに `slide-id`、単独行 Markdown 画像に `element-id` が必要です。不足分はUUID形式でQMDへ追加され、既存IDは維持されます。重複IDはrenderを失敗させます。

画像は直前の `##` 見出しのスライドに紐づき、alt テキストは画像下のキャプションとして使われます。画像layoutは `<qmd-stem>.assets.json` にEMU整数で保存し、同じstable IDがある次回renderで再利用します。layoutがまだなければ `{place=...}` と従来の自動配置が使われます。assetsにはtitle/body/captionを保存しません。

対象は単独行の `![caption](path)` 形式です。

`{place=...}` 属性は、PPTX 後処理で配置候補の優先指定として使えます。対応値は `right` / `bottom` / `bottom_right` です。強制配置ではないため、指定候補に置けない場合は従来の自動選択に fallback します。詳細な仕様、制限、トラブルシュートは [PPTX image placement](docs/image-placement.md) を参照してください。

通常は低レベルスクリプトを直接実行せず、`slidegen render` を使用してください。内部では `scripts/render-current.sh` を呼び出します。

Advanced:

```bash
bash scripts/render-current.sh projects/selfintroduction/selfintroduction_pptx.qmd
```

内部では主に次の処理を行います。

1. 入力 `.qmd` をレンダリング用の一時 `.render.qmd` に変換する
2. 不足IDをQMDへatomicに追加し、単独行のMarkdown画像とIDを一時 `.images.json` に抽出する
3. PPTX テンプレートがあれば `scripts/normalize-pptx-template.js` でレイアウト名を正規化する
4. `quarto render` を実行する
5. QuartoのスライドをQMDの各スライドに対応付けてstable IDを設定し、保存layoutまたは従来の自動配置で画像を追加する
6. slide/pictureのstable IDとEMU画像layoutをPPTX / `.assets.json` に保存する
7. 成功後に一時ファイルを削除する

実行には Bash、Quarto、Node.js、Python 3、`python-pptx`、Pillow などが必要です。Windows では Git Bash または Dev Container / Docker 環境での利用を推奨します。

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

## Docker での利用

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

コンテナ内では、マウントしたリポジトリの `npm run start -- render` を使って `slidegen render` を実行します。対象 QMD と関連ファイルをコンテナから参照できるようにマウントしてください。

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

## 既知の注意点

- `html/template/template.qmd` は `style.css` を参照していますが、現時点でテンプレート内に `style.css` は含まれていません。
- Dockerfile 内の Quarto インストールは 1.9.36 に固定されています。
- PPTX 画像処理では `place` 属性を配置候補の優先指定として扱いますが、強制配置ではなく、置けない場合は自動選択に fallback します。

## Build and Open in Microsoft PowerPoint

目標とする利用手順:

1. Docker Desktop を起動する
2. VS Code で md-slide-tool を開く
3. **Dev Containers: Reopen in Container** を実行する
4. QMD を右クリックして **Build and Open in Microsoft PowerPoint** を選ぶ

**M1のbuild/open機能は実装完了し、Windows実機で成立確認済みです。** Local UI extensionとDev Container Workspace extensionを各hostへ配置し、command表示、cross-host routing、container内QMD build、host path mapping、正しいPPTXのWindows PowerPoint openを確認しました。機能確認には手動VSIX installを使用しました。

Marketplace公開と、手動installなしで通常のReopen in Containerからextensionを自動配置する仕組みは、md-slide-toolの構造が安定した後、正式リリース前に実施する横断的なRelease / Distribution課題です。これらはM1完了条件ではありません。配布設計と将来のrelease gateは [Roadmap](docs/ROADMAP.md) と [M1 workflow notes](docs/M1_POWERPOINT_OPEN.md) を参照してください。

workspace extensionはコンテナ内で既存 `slidegen render` を呼び、`${localWorkspaceFolder}` から渡す `MD_SLIDE_TOOL_HOST_WORKSPACE` を使って `/work/...` の出力pathをWindows host pathへ変換します。結果をVS Code command経由で受け取ったlocal UI extensionが `vscode.Uri.file(hostPath)` と `vscode.env.openExternal` を実行します。build失敗時はPowerPointを開かず、path mapping / host bridgeの失敗はbuild結果を維持します。VSIXは `cd vscode-extension && npm run package` で2つ生成できます。

VS Code 内 PPTX preview、保存時build、PPTX保存監視はありません。実機検証項目は [M1 PowerPoint workflow](docs/M1_POWERPOINT_OPEN.md) を参照してください。
