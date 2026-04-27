# MCP File Tools

A [Model Context Protocol](https://modelcontextprotocol.io) (MCP) server for Node.js. It exposes tools that agents (for example Claude in Cursor or Claude Desktop) can call over stdio: download files from the web, inspect Word template styling, and build new `.docx` files from Markdown while reusing an existing document’s styles.

**Requirements:** Node.js 18 or newer.

## What it does

### `download_file`

Downloads a resource from a URL to disk.

- Tries a normal HTTP(S) `GET` first, including **redirect chains** (301, 302, 303, 307, 308), up to a fixed redirect limit.
- Optionally uses **Playwright (Chromium)** for a **browser-based download** when plain HTTP is not enough (for example JavaScript-triggered downloads, strict bot checks, or some 4xx/5xx responses that still work in a browser).
- **Save location:** If `filename` is an absolute path, the file is written there (parent directories are created). Otherwise the file goes under `~/Downloads/mcp-downloads/` with either the supplied name or a name derived from the URL path.

Use `use_browser: true` to force the browser path when you know the site needs it.

### `extract_docx_styles`

Reads a `.docx` (Office Open XML) and returns **JSON** describing styles, not binary data.

- Parses `word/styles.xml`, document defaults, and (when present) `word/theme/theme1.xml`.
- For each style you get raw `run` / `paragraph` summaries plus **`effectiveRun`** / **`effectiveParagraph`**, which combine document defaults, `basedOn` inheritance, **linked character styles** (`w:link`), **theme font slots** (for example `asciiTheme` resolved through the theme font scheme), and—when useful—the **first paragraph in `word/document.xml`** that uses that style so fonts and sizes reflect **on-page** formatting when Word has applied direct run formatting.
- Includes helpers such as **`primaryLatinFont`**, **`primaryFontSizePt`**, **`styleQuickReference`** (short one-line summaries), **`paragraphStylesUsedInDocument`**, theme colors, and deduplication of repeated `w:style` entries with the same id.

Use this to understand how a template is styled before generating new content.

### `markdown_to_docx`

Creates a **new** `.docx` by **cloning** an existing file’s package (styles, theme, numbering, settings, and so on) and replacing **`word/document.xml`** with content generated from **Markdown**.

- Supply the same template path you care about for styling (`style_docx_path`).
- Supported Markdown includes ATX headings (`#`–`######`), paragraphs, `>` blockquotes, `-` / `*` lists, `1.` ordered lists, and inline `**bold**` and `*italic*` (as direct formatting on runs).
- Headings map to Word’s **Heading 1–9** (and similar) when those styles exist; body text uses **Normal**; blockquotes try **Quote** / **Intense Quote** when present. Simple lists are emitted as Normal paragraphs with bullet or number text unless you extend the tool later.

The converter does not rebuild OOXML from scratch; it keeps the template’s style definitions so output matches that template’s typography and colors as closely as the generator allows.

## Installation

```bash
git clone <repository-url>
cd <repository-directory>   # use your clone folder name; rename to mcp-file-tools if you like
npm install
```

Playwright may download a browser binary on first use. If browser downloads fail, install browsers explicitly:

```bash
npx playwright install chromium
```

## MCP client configuration

Point your MCP host at the server entrypoint with Node. Example for **Claude Desktop** (`claude_desktop_config.json` on macOS: `~/Library/Application Support/Claude/claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "mcp-file-tools": {
      "command": "node",
      "args": ["/absolute/path/to/mcp-file-tools/download-server.js"]
    }
  }
}
```

Restart the client after editing the config.

## Usage examples (natural language)

- “Download `https://example.com/data.csv`.”
- “Save that PDF to `/Users/me/Documents/report.pdf`.”
- “Use browser mode for `https://…` if the normal download fails.”
- “Extract styles from `/path/to/template.docx`.”
- “Turn this Markdown into a Word file at `/path/out.docx` using `/path/to/template.docx` as the style source.”

Exact argument names (`url`, `filename`, `use_browser`, `docx_path`, `markdown`, `style_docx_path`, `output_path`) match the tool schemas the server advertises.

## Project layout

| File                 | Role                                                   |
| -------------------- | ------------------------------------------------------ |
| `download-server.js` | MCP server: tool registration and handlers             |
| `docx-tools.js`      | `.docx` style extraction and Markdown conversion       |
| `package.json`       | Dependencies; see file for exact packages and versions |

## License

MIT. See [LICENSE](LICENSE).

## Disclaimer

This is an independent MCP server and is not affiliated with Anthropic.
