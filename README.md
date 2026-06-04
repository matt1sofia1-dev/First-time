# First-time: Learning to Code

This repository is your personal coding playground! Start with `hello.py` to learn the basics.

## Getting Started

Run your first program:

```bash
python hello.py
```

## What You'll Learn

- **Printing text** — display messages on the screen
- **Variables** — store and reuse information
- **Math** — do calculations with code
- **If/else** — make decisions in your programs
- **Loops** — repeat actions automatically

## Connecting to Claude Desktop via MCP

This repo includes an MCP (Model Context Protocol) server that lets Claude Desktop
run Python snippets, list lessons, and read project files on your behalf.

### Quick setup

1. **Install the dependency:**
   ```bash
   pip install "mcp[cli]"
   ```

2. **Test the server locally:**
   ```bash
   python mcp_server.py
   ```

3. **Add it to Claude Desktop:**

   Open your Claude Desktop config file:
   - **macOS:** `~/Library/Application Support/Claude/claude_desktop_config.json`
   - **Windows:** `%APPDATA%\Claude\claude_desktop_config.json`

   Merge in the snippet from `claude_desktop_config.example.json`, replacing
   `/FULL/PATH/TO/First-time` with the actual path to this folder:

   ```json
   {
     "mcpServers": {
       "first-time-coding": {
         "command": "python",
         "args": ["mcp_server.py"],
         "cwd": "/Users/you/First-time"
       }
     }
   }
   ```

4. **Restart Claude Desktop** — the server appears in the tools menu (hammer icon).

### Available tools

| Tool | What it does |
|------|-------------|
| `run_python` | Execute a small Python snippet and see the output |
| `list_lessons` | Show the lessons available in `hello.py` |
| `read_file` | Read any file inside this project |

### Managing multiple MCP servers

Add more entries under `"mcpServers"` in the same config file. Each key is a
unique name and each value specifies the command to start that server. Claude
Desktop launches them automatically on startup.

## Next Steps

- Edit `hello.py` and experiment with the code
- Break things on purpose — that's how you learn!
- When something goes wrong, read the error message carefully — it usually tells you what happened
