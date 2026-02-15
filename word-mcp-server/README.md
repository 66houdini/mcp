# Word MCP Server

An MCP (Model Context Protocol) server that enables AI agents to control Microsoft Word on Windows.

## Features

| Category | Tools |
|---|---|
| **Text** | Write text, insert paragraph, read selection, read whole document |
| **Structure** | Insert headings (H1–H9), page breaks |
| **Font** | Bold, italic, underline, font name, size, color |
| **Paragraph** | Line spacing, alignment (left/center/right/justify), highlight |
| **Search** | Find & replace (single or all) |
| **Tables** | Insert tables (rows × cols) |
| **Documents** | Create new, save / save-as, list open, switch between, get info |

## Prerequisites

- Windows OS
- Microsoft Word installed
- Python 3.10+

## Installation

```bash
cd word-mcp-server
python -m venv .venv
.venv\Scripts\pip install -e .
```

## Usage

### Running the Server

```bash
.venv\Scripts\python -m word_mcp_server.server
```

Or double-click `start_server.bat`.

### MCP Client Config (Claude Desktop, Cursor, etc.)

```json
{
  "mcpServers": {
    "word": {
      "command": "python",
      "args": ["-m", "word_mcp_server.server"],
      "cwd": "C:/path/to/word-mcp-server"
    }
  }
}
```

## Troubleshooting

- **"RPC server is unavailable"**: Word isn't running. Open Word first, then start the server.
- **"Access Denied"**: Run the server with the same privilege level as Word.
- **Server crashes on second call**: This version fixes that — COM is properly initialized on each call.
