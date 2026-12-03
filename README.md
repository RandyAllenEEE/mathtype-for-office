# MathType for Office

This fork preserves desktop MathType integration for Word and PowerPoint and adds Visio VSDX. Use the local MathType 7 desktop application and Office COM. For Visio, see the [marker and validation workflow](skills/mathtype-for-office/references/visio-workflow.md). The fork finds MathType through the Windows Equation.DSMT4 COM registration for non-default installs.


[![HOL Guard](https://img.shields.io/endpoint?url=https%3A%2F%2Fhol.org%2Fapi%2Fregistry%2Fbadges%2Fplugin%3Fslug%3Djia-ming-zhou-felimet%252Fmathtype-for-word%26metric%3Drelease)](https://hol.org/registry/plugins/jia-ming-zhou-felimet%2Fmathtype-for-word?utm_source=hol_marketplace&utm_medium=plugins_badge&utm_campaign=plugins&utm_content=jia-ming-zhou-felimet%2Fmathtype-for-word&ref=plugin-author-a1ebb28d)

[繁體中文](README-zhTW.md)

An installable AI Agent skill, Codex/Claude plugin, and MCP server for creating editable MathType 7 equations in Microsoft Word, PowerPoint and Visio. Word documents also support MathType-native equation numbering and dynamic cross-references.

## Silent AI-agent operation

When an AI agent edits Word, PowerPoint, or MathType content, it must operate silently in the background: do not show or activate application windows, steal keyboard focus, display modal dialogs, or automate visible UI with mouse or keyboard input. If a requested step cannot be completed silently, stop and report the limitation instead of taking over the user's desktop.

## Features

- Creates genuine, editable `Equation.DSMT4` objects instead of Word OMath, images, or typed Unicode equations.
- Supports inline and centered display equations in DOCX.
- Classifies raw manuscript expressions as inline, unnumbered display, numbered display, or dynamic reference after scanning the complete document; a read-only scan finds plain-text mathematics (including Word sub/superscripts), and a mark step turns reviewed spans into markers.
- Inserts Word equation numbers such as `(1)` and dynamic MathType references.
- Creates native MathType OLE equations directly in qualified PowerPoint/Visio environments, without Word or clipboard transfer; reports an explicit Word compatibility backend otherwise.
- Exports native-host page and formula previews, compares pre-save/reopened appearance and records hash-bound visual review separately from structural checks.
- Preserves the source Office file and validates the generated output.
- Provides a portable cross-agent skill/plugin plus a local MCP server for Codex and Claude hosts; ChatGPT uses the same capability through a remote endpoint or Secure MCP Tunnel.

## Requirements

- Windows 10 or 11.
- The target desktop Office application with COM automation. Word is also required by the compatibility backend.
- Installed Python 3.8 or later. The plugin launcher can find a real executable on `PATH` or a registered Windows installation. Core automation uses the standard library. Visual preview requires [optional imaging packages](requirements-visual.txt).
- PowerShell 7 or later as `pwsh.exe`. When it is missing, the plugin installs PowerShell 7.6 LTS for the current user and tells you; see [PowerShell 7](#powershell-7).
- Desktop **MathType for Windows** from the [MathType download page](https://mathtype.tw/download/).

Install **MathType for Windows**, not only **MathType Add-In for Microsoft 365**. The Word compatibility backend was originally tested with **7.11.1.462**. Native qualification is specific to the host, MathType version, Office build and process bitness listed in [native-backends.json](config/native-backends.json); an exported DLL function alone does not qualify a backend. See [visual verification](skills/mathtype-for-office/references/visual-verification.md) for current checks and limitations.

MathType and Microsoft Office are proprietary products and are not distributed by this repository.

The original Word compatibility tests used the desktop installer `MathType-win-zh-7.11.1.462.exe`. Direct backends were separately verified with MathType `7.8.2.441`; see the [qualification evidence](tests/NATIVE-QUALIFICATION.md).

## Terminal compatibility

The Office bridge is a Windows PowerShell 7 script. The surrounding terminal may be PowerShell 7, Bash on Windows including Git Bash, or CMD, but the bridge process itself must run through `pwsh.exe`.

| Active terminal | Required action |
|---|---|
| PowerShell 7+ | Run the commands directly with `pwsh.exe`. |
| Bash on Windows, including Git Bash | Invoke Windows `pwsh.exe`. |
| WSL Bash | Invoke Windows `pwsh.exe`; Linux `pwsh` cannot automate Windows Office COM. |
| CMD | Invoke `pwsh.exe` with the same arguments. |
| Windows PowerShell 5.1 | Do not run the bridge in 5.1. Switch to Git Bash or CMD and invoke `pwsh.exe`. |
| No `pwsh.exe` | Let the MCP server install PowerShell 7, or run `scripts/ensure-pwsh.ps1` as shown below. |

The following command works from PowerShell 7, Git Bash, and CMD:

```console
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File scripts/mathtype-word.ps1 -Action probe
```

### PowerShell 7

The Codex plugin uses CMD to launch the Python MCP server. Windows PowerShell 5.1 resolves Python at startup, then exits on the regular launch path. Codex uses the shared launcher for Python paths containing non-ASCII characters. Claude Code uses the shared Windows PowerShell launcher directly. Both launchers prefer a real Python executable on `PATH` and can also find registered Windows installations. Set `MATHTYPE_OFFICE_PYTHON` to an absolute `python.exe` path to choose a specific runtime. Install the optional imaging packages into that same runtime. For manual registration, use the absolute launcher path or the absolute interpreter and server paths. [Windows launcher details](skills/mathtype-for-office/references/installation-matrix.md#windows-mcp-launcher)

The Office bridge runs in PowerShell 7. When no PowerShell 7 exists, the first tool call that needs it installs PowerShell 7.6.6 (LTS) for the current user and tells you what it installed:

- The official ZIP release of PowerShell from GitHub, accepted only when its SHA-256 matches the hash pinned in `scripts/ensure-pwsh.ps1` and `pwsh.exe` is validly signed by Microsoft.
- Installed into `%USERPROFILE%\.mathtype-for-word\PowerShell\<version>`. No administrator rights, prompt, PATH change, or registry change; only this plugin uses it, and deleting the folder removes it. It is updated only with a new release of this plugin.
- A download of about 106 MB that takes about 300 MB on disk. While it runs, a tool call answers that PowerShell 7 is being installed and where; the call after it finishes reports what was installed, and the next one does the work.

Without MCP, run the same installer from any terminal; it prints the `pwsh.exe` path to use, and the download can take several minutes. `python scripts/mathtype_batch.py render` installs it the same way when needed:

```console
powershell.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts/ensure-pwsh.ps1
```

When the download is blocked (offline, a proxy, or a policy), install PowerShell 7 yourself, for example with the MSI installer (`winget install --id Microsoft.PowerShell --source winget --installer-type wix`, administrator rights), or see the [Microsoft PowerShell update FAQ](https://learn.microsoft.com/zh-tw/powershell/scripting/install/microsoft-update-faq?view=powershell-7.6).

## Install with an AI agent

If you want to use MathType for Word and PowerPoint in Claude Code, Claude Desktop, Codex, or ChatGPT Desktop, paste the following prompt. The agent will configure it for the current environment:

```text
Install or upgrade MathType for Office from https://github.com/RandyAllenEEE/mathtype-for-office. Detect my available terminal and use PowerShell 7, Bash on Windows including Git Bash, or CMD. Do not run the Office bridge under Windows PowerShell 5.1; if 5.1 is active, switch to Git Bash or CMD and invoke Windows pwsh.exe. From WSL Bash, invoke Windows pwsh.exe rather than Linux pwsh. If pwsh.exe is missing, run scripts/ensure-pwsh.ps1 with Windows powershell.exe, which installs PowerShell 7 for the current user, and tell me what it installed; if it fails, stop and tell me to install PowerShell 7 using https://learn.microsoft.com/zh-tw/powershell/scripting/install/microsoft-update-faq?view=powershell-7.6. Verify the desktop MathType executable and the Office application needed by the task, for Codex and Claude Code, install or upgrade the plugin from the repository's marketplace (`codex plugin marketplace add RandyAllenEEE/mathtype-for-office` or `codex plugin marketplace upgrade mathtype-for-office`, then `codex plugin add mathtype-for-office@mathtype-for-office`; `claude plugin marketplace add RandyAllenEEE/mathtype-for-office` or `claude plugin marketplace update mathtype-for-office`, then `claude plugin install` or `claude plugin update mathtype-for-office@mathtype-for-office`) and do not also copy the skill or register the MCP server by hand; if a hand registration or a copied skill already exists, tell me and ask before removing it; for other hosts, install the portable skill and register the local stdio MCP server; run the relevant MathType probes and the repository tests, preserve existing agent configuration, and report every changed file. Do not claim success unless the outputs contain editable Equation.DSMT4 objects and validation returns ok: true.
```

Then tell your agent which DOCX or PPTX file to edit and describe the required equations.

Platform-specific skill locations and MCP configuration are documented in the [installation matrix](skills/mathtype-for-office/references/installation-matrix.md).

## Add the skill and MCP to each agent

Replace `<REPO_ROOT>` with the absolute local checkout path. Preserve existing MCP entries when editing configuration files.

### Codex

Install the plugin from this repository's marketplace. The plugin carries the skill and the MCP server, starts the server from its installed folder, sets the 1200 s tool limit and forwards the `MATHTYPE_*` settings:

```console
codex plugin marketplace add RandyAllenEEE/mathtype-for-office
codex plugin add mathtype-for-office@mathtype-for-office
```

To upgrade, run `codex plugin marketplace upgrade mathtype-for-office` and then the `codex plugin add` command again. Restart Codex after installing or upgrading.

To register the parts by hand instead, copy `skills/mathtype-for-office` to `%USERPROFILE%\.codex\skills\mathtype-for-office` or `%USERPROFILE%\.agents\skills\mathtype-for-office`, then register the server:

```console
codex mcp add mathtype-for-office -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File "<REPO_ROOT>\scripts\run-mcp.ps1"
codex mcp get mathtype-for-office
```

Codex ends a tool call after 300 s by default, and one Word session of a render can run longer. Add the limit the plugin itself sets to the server's entry in `%USERPROFILE%\.codex\config.toml`; a manifest that needs several sessions still belongs in the background (`background: true`):

```toml
[mcp_servers.mathtype-for-office]
tool_timeout_sec = 1200
```

Codex passes MCP servers only a fixed set of environment variables. To change `MATHTYPE_OFFICE_TIMEOUT_SECONDS` or another `MATHTYPE_*` setting, list it in `env_vars` in the same entry.

Use the plugin or the hand registration, not both: a server registered with `codex mcp add` under the same name takes precedence over the plugin's server. The plugin forwards `MATHTYPE_OFFICE_PYTHON`, `MATHTYPE_WORD_POWERSHELL`, `MATHTYPE_OFFICE_TIMEOUT_SECONDS` (or its 1.3.0 name `MATHTYPE_WORD_TIMEOUT_SECONDS`) and `MATHTYPE_BRIDGE_LOCK_WAIT_SECONDS`.

### Claude Code

Install the plugin from this repository's marketplace:

```console
claude plugin marketplace add RandyAllenEEE/mathtype-for-office
claude plugin install mathtype-for-office@mathtype-for-office
```

To upgrade, run `claude plugin marketplace update mathtype-for-office` and `claude plugin update mathtype-for-office@mathtype-for-office`.

To register the parts by hand instead, copy `skills/mathtype-for-office` to `%USERPROFILE%\.claude\skills\mathtype-for-office`, then register the server:

```console
claude mcp add --scope user mathtype-for-office -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File "<REPO_ROOT>\scripts\run-mcp.ps1"
claude mcp get mathtype-for-office
```

Use the plugin or the hand registration, not both, or Claude Code loads two servers and two skills. Restart Claude Code after installing or upgrading.

### Claude Desktop

Upload `dist/mathtype-for-office.skill` from **Customize > Skills**. Then merge this server into `%APPDATA%\Claude\claude_desktop_config.json` and restart Claude Desktop:

```json
{
  "mcpServers": {
    "mathtype-for-office": {
      "command": "powershell.exe",
      "args": ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File",
               "<REPO_ROOT>\\scripts\\run-mcp.ps1"]
    }
  }
}
```

See Anthropic's [skill upload instructions](https://support.claude.com/en/articles/12512180-use-skills-in-claude) and [local MCP setup guide](https://modelcontextprotocol.io/docs/develop/connect-local-servers).

### ChatGPT Desktop

If **Plugins** is available for the account or workspace, install or enable the packaged capability through the supported [ChatGPT plugin workflow](https://help.openai.com/en/articles/20001256). ChatGPT Desktop does not automatically discover this local repository. OpenAI's current full-MCP documentation applies to ChatGPT web; do not assume the desktop app has the same developer-mode surface unless it is visible for the account.

ChatGPT cannot connect directly to the bundled local stdio MCP command. It requires a remote MCP endpoint or [Secure MCP Tunnel](https://help.openai.com/en/articles/12584461-developer-mode-and-full-mcp-connectors-in-chatgpt-beta), with Developer mode or Apps enabled as allowed by the account or workspace. Because MathType automation must execute on the interactive Windows desktop, the endpoint or tunnel must route execution to that Windows host. This repository currently ships only the local stdio server.

## Equation typography

Apply one notation standard throughout the document, including equations, inline math, prose, captions, and symbol definitions.

| Mathematical role | Style |
|---|---|
| Scalar variables and variable Greek letters | Italic |
| Vectors | Bold lowercase |
| Matrices and tensors | Bold uppercase |
| Function names, operators, acronyms, and descriptive labels | Upright Roman |
| Mathematical constants, differential symbols, and SI units | Upright Roman |
| Numeric subscripts and superscripts | Upright; symbolic indices remain italic |

Use MathType styling or MathML `mathvariant`; do not imitate bold or italic mathematics with Unicode presentation characters. Preserve the document's selected math font family unless a journal or user specifies another one. IEEE requires variables to remain italic in both prose and equations, vectors to be bold, and functions to be upright. See the [IEEE Mathematics Style Guide](https://journals.ieeeauthorcenter.ieee.org/wp-content/uploads/sites/7/Editing-Mathematics.pdf) and [IEEE Math Typesetting Guide](https://journals.ieeeauthorcenter.ieee.org/wp-content/uploads/sites/7/IEEE-Math-Typesetting-Guide-for-LaTeX-Users.pdf).

Detailed bilingual prose and typography rules are in the [academic equation style reference](skills/mathtype-for-office/references/academic-equation-style.md).

## Supported outputs

| Format | MathType result | Numbering and references |
|---|---|---|
| Word `.docx` | Inline or centered display `Equation.DSMT4` OLE | MathType-native numbers and dynamic references |
| PowerPoint `.pptx` | Centered floating `Equation.DSMT4` OLE created directly in PowerPoint | Word-style MathType numbering and references are not available in PowerPoint and are not imitated |
| Visio `.vsdx` | Native-size floating `Equation.DSMT4` OLE at standalone marker positions | Word numbering/reference fields remain a Word feature |

PowerPoint and Visio accept `backend: "auto" | "native" | "word_bridge"`. Qualified native creation keeps the target host and MathType hidden and uses neither Word nor the clipboard. `auto` reports `backend_used` and any fallback reason; `native` refuses an unqualified environment. The compatibility backend creates the MathType object in hidden Word and explicitly pastes an embedded, non-linked OLE object. No backend uses mouse, keyboard, focus, `AppActivate`, or `SendKeys`.

### Native preview and actual visual review

After the final render, call `preview_mathtype_office_document` with absolute `document_path`, a new `review_dir`, the manifest, and the render's `render_report_path`. Install optional visual dependencies explicitly when needed: `python -m pip install -r requirements-visual.txt`. The server never installs these packages itself.

The preview returns page PNGs, formula crops, before/after comparisons, native-data diagnostics and a `review.json`. Inspect the images, then call `record_mathtype_visual_review` with its source SHA-256 and complete page/formula coverage. `ok: true` from render is structural success; exported previews remain **pending** until reviewed. A changed document, manifest or image invalidates the old review. These are background native-host exports, not desktop screenshots. Cross-application copying is a development/release regression test, not part of every user render.

## Verify the installation

```console
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File scripts/mathtype-word.ps1 -Action probe
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File scripts/mathtype-word.ps1 -Action probe-pptx
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File tests/run-tests.ps1 -IncludeLiveOffice
```

### Quick AI-agent test prompt

Paste this prompt into an AI agent after installing the toolkit:

```text
Use the installed MathType for Word and PowerPoint toolkit for a smoke test. Run both prerequisite probes, then use evals/fixtures/en-paper-draft.docx with en-word-manifest.json and evals/fixtures/en-presentation-draft.pptx with en-powerpoint-manifest.json to create new temporary DOCX and PPTX outputs. Keep Word, PowerPoint, and MathType silent and hidden throughout; do not overwrite the source fixtures. Validate both outputs and report their paths, MathType object counts, Word native number/reference counts, and the PowerPoint mathml_verified count. Do not claim success unless both validations return ok: true.
```

The bridge preserves source files, validates each temporary Office file before atomic publication, and refuses to replace an existing output unless `-Overwrite` is explicit. It removes the current run's tokenized temporary sibling on handled exits and sweeps only matching siblings older than 24 hours; MCP timeouts request cleanup with the same per-run token.

Large Word documents render in resumable batches of fresh Word sessions (`batch_size`, default 40), optionally in the background with `get_mathtype_render_status` for progress; the output is published only after strict validation of the whole manifest. One render job runs at a time. A timeout terminates only Office processes the bridge logged as its own, and PowerPoint work never closes a PowerPoint instance the user already had open.

## Repository layout

| Path | Purpose |
|---|---|
| `skills/mathtype-for-office/` | Cross-agent skill, references, and launcher |
| `scripts/` | Office automation bridge, MCP server, and packager |
| `config/defaults.json` | Default Word equation-number profile |
| `evals/fixtures/` | Real Chinese and English DOCX/PPTX evaluation inputs |
| `tests/` | Static, MCP, live Office, rendering, and packaging checks |
| `CHANGELOG.md` | Changes in each release |

## Packaging

```console
python scripts/package_plugin.py
```

The command creates `dist/mathtype-for-office-plugin.zip` and its SHA-256 file. The standalone skill package is `dist/mathtype-for-office.skill`.

## Support

If you encounter any problems, please open a [GitHub Issue](https://github.com/felimet/mathtype-for-word/issues) to report them and discuss solutions.

## License

[MIT](LICENSE)

## Version 1.7.0: local skill tasks

The MCP tool surface remains unchanged. The skill invokes packaged commands, which share execution protection with MCP:

```powershell
python scripts/mathtype_office.py inspect-word-numbering --input C:\work\input.docx
python scripts/mathtype_office.py scan-visio --input C:\work\input.vsdx --output C:\work\scan.json
python scripts/mathtype_office.py repair-visio --input C:\work\input.vsdx --output C:\work\repaired.vsdx --manifest C:\work\repair.json
```

Use absolute paths and a distinct repair output. The installed skill wrapper resolves these scripts without a checkout. See [Visio repair](skills/mathtype-for-office/references/visio-repair.md) for hash-bound selected targets and native OLE/EMF rebuilding, and [native numbering](skills/mathtype-for-office/references/numbering-and-references.md) for template rules, `word_options`, chapter boundaries and styles. This release controls numbering and paragraph styles; it preserves formula-internal styling.

Repair exports the old display, regenerated reference and reopened output. Machine success leaves visual review pending; inspect actual pages/crops and record the result. Unsupported or damaged native data is reported rather than guessed. Real-fault coverage and host-export checks do not imply arbitrary future Visio edits are safe.

## Version 1.8.0: 19 MCP tools and four losslessly migrated skills

The complete plugin now exposes `mathtype-for-office` (unknown host/cross-host/legacy explicit entry), `mathtype-word` (equations, native numbering, paragraph/number styles, references, batch recovery), `mathtype-powerpoint` (creation, placement, dimensions, acceptance), and `mathtype-visio` (insertion, offline scan, selected repair, layout protection). All four are implicitly discoverable and share one MCP service. Existing `$mathtype-for-office` calls and the standalone `.skill` package retain the complete three-host workflows through bundled references.

Three existing local commands are also MCP tools, bringing the total from 16 to 19: `inspect_mathtype_word_numbering(document_path)`, `scan_mathtype_visio_equations(drawing_path)`, and `repair_mathtype_visio_drawing(input_path, output_path, source_sha256, targets, overwrite=false)`. Scan is offline; repair synchronously uses the existing implementation, hash-bound selected targets and separate output. The original 16 schemas, all CLI commands and file manifests remain compatible. See [tool contracts](skills/mathtype-for-office/references/mcp-tools.md).

The Version 1.7.0 section above describes the historical local-only surface. This migration retains every original workflow section and reference, with only necessary interface/path/version adaptations. The [migration map](tests/SKILL-MIGRATION.md) and exact baseline tests track coverage. Numbering, generation, repair, batch and visual engines are preserved; no background task system is added.

Upgrade the existing marketplace/plugin using the commands in the installation section; do not duplicate the server registration. Verify the installed revision and 1.8.0 version, discover all four skills and 19 MCP tools, and actually call the new tools. Exported previews still require actual image inspection and a hash-bound review record; machine, visual and untested cases are reported separately. [1.8.0 verification](tests/MIGRATION-QUALIFICATION.md) records the tested environment and evidence.

## Version 1.8.2

Add MathType-native right numbers and references to existing Word equations using a read-only preview and a separate approved output. Chapter and section numbering follows the document or supplied template. See the [existing-formula numbering workflow](skills/mathtype-for-office/references/numbering-and-references.md#add-numbers-or-references-to-existing-formulas).

## Version 1.8.1: preservation corrections

Word field updates now retain actual per-story/per-pass return values and report the final reopened refresh. Unresolved errors return failure and identify the saved copy as diagnostic; first-pass errors resolved on pass two do not cause a false failure. Native MathType validation and actual visual review remain separate.

Inherited simple-number-only advice now follows the existing explicit/template/default chapter rules. The complete upstream standalone/EndNote output coordination rules and their original assertions are restored, with current names and protection for review evidence and recovery checkpoints. See [bounded corrections and verification](tests/PRESERVATION-CORRECTIONS.md). The four skills, 19 tools, existing input schemas and generation/batch/repair paths remain compatible.
