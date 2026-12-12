#!/usr/bin/env node

import fs from "fs";
import path from "path";
import { Command } from "commander";
import { fileURLToPath } from "url";
import { spawn } from "child_process";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, "..");
const pythonCommand = process.platform === "win32" ? "python" : "python3";
const mcpTemplatesRoot = path.join(rootDir, "mcp", "templates");

const program = new Command();

function copyDirectoryContents(srcDir, destDir, excludeFiles = []) {
    const entries = fs.readdirSync(srcDir, { withFileTypes: true });

    for (const entry of entries) {
        if (excludeFiles.includes(entry.name)) continue;

        const srcPath = path.join(srcDir, entry.name);
        const destPath = path.join(destDir, entry.name);

        if (entry.isDirectory()) {
            fs.mkdirSync(destPath, { recursive: true });
            copyDirectoryContents(srcPath, destPath, []);
        } else {
            fs.copyFileSync(srcPath, destPath);
        }
    }
}

program
    .name("slidegen")
    .description("Markdown / Quarto project generator")
    .version("1.0.0");

program
    .command("new")
    .description("新しいプロジェクトを作成する")
    .argument("<name>", "プロジェクト名")
    .requiredOption("--type <type>", "出力形式")
    .option("--template <template>", "テンプレート名", "template")
    .action((name, options) => {
        const type = options.type;
        const template = options.template;

        const templatesRoot = path.join(rootDir, "templates");
        if (!fs.existsSync(templatesRoot)) {
            console.error("templates フォルダが見つかりません");
            process.exit(1);
        }

        const supportedTypes = fs.readdirSync(templatesRoot).filter((entry) => {
            const fullPath = path.join(templatesRoot, entry);
            return fs.statSync(fullPath).isDirectory();
        });

        if (!supportedTypes.includes(type)) {
            console.error(`未対応の type です: ${type}`);
            console.error(`利用可能: ${supportedTypes.join(", ")}`);
            process.exit(1);
        }

        const projectDir = path.join(rootDir, "projects", name);
        const imgDir = path.join(projectDir, "img");
        const readmePath = path.join(projectDir, "README.md");
        const qmdFileName = `${name}_${type}.qmd`;
        const qmdFilePath = path.join(projectDir, qmdFileName);

        const templateDir = path.join(rootDir, "templates", type, template);

        if (!fs.existsSync(templateDir) || !fs.statSync(templateDir).isDirectory()) {
            console.error(`テンプレートフォルダが見つかりません: ${templateDir}`);
            process.exit(1);
        }

        const templateFiles = fs.readdirSync(templateDir, { withFileTypes: true });

        const qmdFiles = templateFiles
            .filter((entry) => entry.isFile() && entry.name.endsWith(".qmd"))
            .map((entry) => entry.name);

        if (qmdFiles.length === 0) {
            console.error(`qmdファイルが見つかりません: ${templateDir}`);
            process.exit(1);
        }

        if (qmdFiles.length > 1) {
            console.error(`qmdファイルが複数あります（1つだけにしてください）: ${templateDir}`);
            qmdFiles.forEach((file) => console.error(` - ${file}`));
            process.exit(1);
        }

        const templateQmdName = qmdFiles[0];
        const templateQmdPath = path.join(templateDir, templateQmdName);

        fs.mkdirSync(projectDir, { recursive: true });
        fs.mkdirSync(imgDir, { recursive: true });

        if (!fs.existsSync(readmePath)) {
            fs.writeFileSync(readmePath, `# ${name}\n`, "utf8");
        }

        if (fs.existsSync(qmdFilePath)) {
            console.error(`すでに存在します: ${qmdFilePath}`);
            process.exit(1);
        }

        const templateContent = fs.readFileSync(templateQmdPath, "utf8");
        const outputContent = templateContent.replaceAll("{{TITLE}}", name);

        fs.writeFileSync(qmdFilePath, outputContent, "utf8");

        copyDirectoryContents(templateDir, projectDir, [templateQmdName]);

        console.log(`作成しました: ${qmdFilePath}`);

        spawn("code", [qmdFilePath], {
            stdio: "inherit",
            shell: true,
        });
    });

program
    .command("list-templates")
    .description("利用可能なテンプレート一覧を表示")
    .action(() => {
        const templatesRoot = path.join(rootDir, "templates");

        if (!fs.existsSync(templatesRoot)) {
            console.error("templates フォルダが見つかりません");
            process.exit(1);
        }

        const types = fs.readdirSync(templatesRoot);

        types.forEach((type) => {
            const typePath = path.join(templatesRoot, type);
            if (!fs.statSync(typePath).isDirectory()) return;

            const templateDirs = fs.readdirSync(typePath).filter((entry) => {
                const fullPath = path.join(typePath, entry);
                return fs.statSync(fullPath).isDirectory();
            });

            if (templateDirs.length > 0) {
                console.log(`${type}:`);
                templateDirs.forEach((t) => {
                    if (t === "template") {
                        console.log(`  - ${t} (default)`);
                    } else {
                        console.log(`  - ${t}`);
                    }
                });
                console.log("");
            }
        });
    });

program
    .command("render")
    .description("既存のPPTXレンダリング処理でQMDファイルをレンダリングする")
    .argument("<file>", "PPTX向けQMDファイル")
    .action(async (file) => {
        const absoluteQmdPath = path.resolve(file);

        if (!fs.existsSync(absoluteQmdPath)) {
            console.error(`Error: input file not found: ${absoluteQmdPath}`);
            process.exitCode = 1;
            return;
        }

        if (!fs.statSync(absoluteQmdPath).isFile()) {
            console.error(`Error: input is not a file: ${absoluteQmdPath}`);
            process.exitCode = 1;
            return;
        }

        if (path.extname(absoluteQmdPath).toLowerCase() !== ".qmd") {
            console.error(`Error: input must be a .qmd file: ${absoluteQmdPath}`);
            process.exitCode = 1;
            return;
        }

        const entryPath = path.join(rootDir, "scripts", "m3_entry.py");

        if (!fs.existsSync(entryPath) || !fs.statSync(entryPath).isFile()) {
            console.error(`Error: render entry not found: ${entryPath}`);
            process.exitCode = 1;
            return;
        }

        process.exitCode = await new Promise((resolve) => {
            const child = spawn("python3", [entryPath, "render", absoluteQmdPath], {
                stdio: "inherit",
                shell: false,
            });

            child.once("error", (error) => {
                console.error(`Error: failed to start Bash: ${error.message}`);
                resolve(1);
            });

            child.once("close", (code, signal) => {
                if (signal) {
                    console.error(`Error: render process terminated by signal: ${signal}`);
                    resolve(1);
                    return;
                }

                resolve(code ?? 1);
            });
        });
    });

const templateCommand = program
    .command("template")
    .description("MCP の PowerPoint テンプレートを管理する");

templateCommand
    .command("extract")
    .description("見本デッキとスライド対応表からスタイルファイルを生成する")
    .argument("<deck.pptx>", "見本デッキの PPTX ファイル")
    .requiredOption("--map <map.json>", "スライド番号とパーツ名の対応表")
    .requiredOption("--out <style.css>", "出力するスタイルファイル")
    .action(async (deck, options) => {
        const entryPath = path.join(rootDir, "scripts", "m6_extract.py");
        process.exitCode = await new Promise((resolve) => {
            const child = spawn(pythonCommand, [entryPath, deck, "--map", options.map, "--out", options.out], {
                stdio: "inherit",
                shell: false,
            });
            child.once("error", (error) => {
                console.error(`Error: failed to start template extract: ${error.message}`);
                resolve(1);
            });
            child.once("close", (code, signal) => resolve(signal ? 1 : (code ?? 1)));
        });
    });

templateCommand
    .command("new")
    .description("waves_blue の4枚見本から MCP テンプレートを作成する")
    .argument("<id>", "英小文字で始まるテンプレート ID (例: product_blue)")
    .action((templateId) => {
        if (!/^[a-z][a-z0-9_-]{0,62}$/.test(templateId) || /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(templateId)) {
            console.error("Error: template id must start with a lowercase letter and contain only lowercase letters, digits, _ or - (max 63 characters)");
            process.exitCode = 1;
            return;
        }

        const sourceDir = path.join(mcpTemplatesRoot, "waves_blue");
        const sampleDeck = path.join(sourceDir, "sample_template.pptx");
        const styleFile = path.join(sourceDir, "style.css");
        const destinationDir = path.join(mcpTemplatesRoot, templateId);
        if (!fs.existsSync(sampleDeck) || !fs.existsSync(styleFile)) {
            console.error(`Error: waves_blue sample files are missing: ${sourceDir}`);
            process.exitCode = 1;
            return;
        }
        if (fs.existsSync(destinationDir)) {
            console.error(`Error: template already exists: ${destinationDir}`);
            process.exitCode = 1;
            return;
        }

        fs.mkdirSync(destinationDir, { recursive: false });
        try {
            fs.copyFileSync(sampleDeck, path.join(destinationDir, "template.pptx"), fs.constants.COPYFILE_EXCL);
            fs.copyFileSync(styleFile, path.join(destinationDir, "style.css"), fs.constants.COPYFILE_EXCL);
        } catch (error) {
            fs.rmSync(destinationDir, { recursive: true, force: true });
            console.error(`Error: failed to create template: ${error.message}`);
            process.exitCode = 1;
            return;
        }

        console.log(`Created MCP template: ${destinationDir}`);
        console.log("Edit template.pptx (the 4-slide visual reference) and style.css to customize it.");
        console.log("The MCP template catalog discovers this folder automatically.");
    });

program
    .command("import")
    .description("M3 managed PPTXから対応するQMDへ手動インポートする")
    .argument("<file>", "M3-managed PPTXファイル")
    .action(async (file) => {
        const absolutePptxPath = path.resolve(file);
        if (!fs.existsSync(absolutePptxPath) || !fs.statSync(absolutePptxPath).isFile()) {
            console.error(`Error: PPTX file not found: ${absolutePptxPath}`);
            process.exitCode = 1;
            return;
        }
        if (path.extname(absolutePptxPath).toLowerCase() !== ".pptx") {
            console.error("Error: input must be a .pptx file");
            process.exitCode = 1;
            return;
        }
        const entryPath = path.join(rootDir, "scripts", "m3_entry.py");
        process.exitCode = await new Promise((resolve) => {
            const child = spawn("python3", [entryPath, "import", absolutePptxPath], {
                stdio: "inherit",
                shell: false,
            });
            child.once("error", (error) => {
                console.error(`Error: failed to start M3 import: ${error.message}`);
                resolve(1);
            });
            child.once("close", (code, signal) => resolve(signal ? 1 : (code ?? 1)));
        });
    });

program
    .command("status")
    .description("managed PPTX/QMDの同期チェックポイント状態を表示する")
    .argument("<file>", "M3-managed PPTXまたは対応するQMDファイル")
    .action(async (file) => {
        const absolutePath = path.resolve(file);
        if (!fs.existsSync(absolutePath) || !fs.statSync(absolutePath).isFile()) {
            console.error(`Error: input file not found: ${absolutePath}`);
            process.exitCode = 1;
            return;
        }
        if (![".qmd", ".pptx"].includes(path.extname(absolutePath).toLowerCase())) {
            console.error("Error: input must be a .qmd or .pptx file");
            process.exitCode = 1;
            return;
        }
        const entryPath = path.join(rootDir, "scripts", "m3_entry.py");
        process.exitCode = await new Promise((resolve) => {
            const child = spawn(pythonCommand, [entryPath, "status", absolutePath], {
                stdio: "inherit",
                shell: false,
            });
            child.once("error", (error) => {
                console.error(`Error: failed to start status command: ${error.message}`);
                resolve(1);
            });
            child.once("close", (code, signal) => resolve(signal ? 1 : (code ?? 1)));
        });
    });

for (const [commandName, actionName] of [["pause", "pause"], ["resume", "resume"]]) {
    program
        .command(commandName)
        .description(commandName === "pause" ? "自動同期を一時停止する" : "自動同期を再開する")
        .argument("<file>", "M3-managed PPTXまたは対応するQMDファイル")
        .action(async (file) => {
            const absolutePath = path.resolve(file);
            if (!fs.existsSync(absolutePath) || !fs.statSync(absolutePath).isFile()) {
                console.error(`Error: input file not found: ${absolutePath}`);
                process.exitCode = 1;
                return;
            }
            if (![".qmd", ".pptx"].includes(path.extname(absolutePath).toLowerCase())) {
                console.error("Error: input must be a .qmd or .pptx file");
                process.exitCode = 1;
                return;
            }
            const entryPath = path.join(rootDir, "scripts", "m3_entry.py");
            process.exitCode = await new Promise((resolve) => {
                const child = spawn(pythonCommand, [entryPath, actionName, absolutePath], {
                    stdio: "inherit",
                    shell: false,
                });
                child.once("error", (error) => {
                    console.error(`Error: failed to start ${commandName} command: ${error.message}`);
                    resolve(1);
                });
                child.once("close", (code, signal) => resolve(signal ? 1 : (code ?? 1)));
            });
        });
}

program
    .command("watch")
    .description("managed PPTX/QMD pairをpollingで監視し、安定した状態遷移をJSON Linesで出力する")
    .argument("<file>", "M3-managed PPTXまたは対応するQMDファイル")
    .option("--interval-ms <milliseconds>", "polling間隔（ミリ秒）", "500")
    .option("--emit-initial", "初回判定もJSON Linesイベントとして出力する")
    .option("--sync", "安定したQMD変更を既存render経路でPPTXへ同期する")
    .action(async (file, options) => {
        const absolutePath = path.resolve(file);
        if (!fs.existsSync(absolutePath) || !fs.statSync(absolutePath).isFile()) {
            console.error(`Error: input file not found: ${absolutePath}`);
            process.exitCode = 1;
            return;
        }
        if (![".qmd", ".pptx"].includes(path.extname(absolutePath).toLowerCase())) {
            console.error("Error: input must be a .qmd or .pptx file");
            process.exitCode = 1;
            return;
        }
        const intervalMs = Number(options.intervalMs);
        if (!Number.isInteger(intervalMs) || intervalMs < 10) {
            console.error("Error: --interval-ms must be an integer of at least 10");
            process.exitCode = 1;
            return;
        }
        const entryPath = path.join(rootDir, "scripts", "m3_entry.py");
        process.exitCode = await new Promise((resolve) => {
            const args = [entryPath, "watch", absolutePath, "--interval-ms", String(intervalMs)];
            if (options.emitInitial) args.push("--emit-initial");
            if (options.sync) args.push("--sync");
            const child = spawn(pythonCommand, args, {
                stdio: "inherit",
                shell: false,
            });
            const forwardInterrupt = () => child.kill("SIGINT");
            process.once("SIGINT", forwardInterrupt);
            child.once("error", (error) => {
                process.removeListener("SIGINT", forwardInterrupt);
                console.error(`Error: failed to start watch command: ${error.message}`);
                resolve(1);
            });
            child.once("close", (code, signal) => {
                process.removeListener("SIGINT", forwardInterrupt);
                resolve(signal ? 1 : (code ?? 1));
            });
        });
    });

await program.parseAsync(process.argv);
