# DSH Office Tools

Office Tools 0.1.7 supports DeepSeek Harness 0.2.2-rc.4 and 0.2.2-rc.5 with Node.js 24.9 or newer. Run these commands in a POSIX shell to install the tagged package and provision its Python runtime in a fresh web profile.

```sh
dsh plugin --profile web add 'github:averyjohnkucan-arch/dsh-office-tools#v0.1.7' --config.ignore-scripts=true
node "${DSH_HOME:-$HOME/.dsh}/profiles/web/node_modules/dsh-office-tools/scripts/setup.js"
```

On any platform, **Settings → Office Tools** also installs the Office runtime. Setup downloads Python dependencies for the bundled Office-MCP server. Office Tools uses no model weights. Tool Manager builds with registered-skill search keep the Office editing tools and all three skills behind `tool_selection` by default. Their equivalent saved settings are `{"version":3,"tools":{}}`.

The plugin bundles the [gawirable/office-mcp](https://github.com/gawirable/office-mcp) server at commit `cf210cb6581f33cf3ceb57cf1defff4fc58d050b`. It registers 47 MCP tools with DSH, including 43 Excel, Word and PowerPoint editing tools. It also registers three skills, `office-excel`, `office-word-editing` and `office-pptx-editing`. Use `office_present` to attach finished files.

## Stock Office tools

This bundle replaces the stock Office tool and skill provider in DSH Web Standard and PTC presets. It keeps general DSH tools such as `present` and the web document preview. New conversations use the plugin’s Office-MCP tools. Existing conversations with an older preset revision cannot invoke the stock Office tools while this plugin is loaded.

This release exposes the plugin’s existing editing and export tools. Visual model previews and explicit workbook recalculation from the stock Office provider are unavailable in replacement mode. Exporting PDF or HTML still requires LibreOffice. Remove the bundle from the profile to restore the stock Office skills and tools.

## Setup

In Harness, open **Settings → Office Tools**, then choose **Install Office runtime**. The readiness check verifies the Python libraries for Word, Excel and PowerPoint.

Run `node scripts/setup.js` from the installed plugin directory, or select `office_tools(action="setup")` in DSH. Setup creates an isolated Python environment under `$DSH_HOME/dsh-office-tools/venv`. It requires Python 3.10+ (`python3` on Linux, `python` on Windows). If Python lacks pip, setup uses the official PyPA bootstrap inside the isolated environment. `--python /path/to/python` and `--data-dir /path/to/state` override setup locations.

DSH plugin configuration supports `dataDir`, `pythonExecutable` (an already provisioned Python containing the dependencies) and `sofficeExecutable`. Excel, Word and PowerPoint editing works without LibreOffice. PDF/HTML conversion requires a separate LibreOffice installation. Python packages are installed on the target computer; they are not committed into this repository. Bundled source and tool schemas ship with the plugin.

## Model workflow

Ask DSH to create an Excel workbook. Tool discovery can find `office_tools`, the `office-excel` skill and the `office_excel_*` tools by their descriptions. The model creates and edits a workspace file, verifies it, then calls `office_present` so the user gets the editable XLSX attachment. Formula strings are preserved; formula caches are not proof of recalculation. Existing external files must first be copied into the conversation workspace. Paths and symlink targets are restricted to that workspace.

Word and PowerPoint tools use the same workflow with `office_word_*` and `office_pptx_*`. MCP failures are surfaced rather than presented as successful edits. Connections close when the plugin unloads.

The bundled chart adapter fixes upstream category-column and headerless-range handling; the patch is recorded in vendor/office-mcp/UPSTREAM.md.

## Validation

`node --test test/*.test.js` exercises real MCP workbook creation, formula/data writes, formatting, chart creation, readback and the DSH tool/skill registry and attachment output. Tests require setup first. Windows path/runtime branches are included, but native Windows execution has not been tested on the Linux development host.
