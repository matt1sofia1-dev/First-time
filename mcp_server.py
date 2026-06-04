"""
MCP Server for the First-time coding playground.

Exposes tools that Claude Desktop can use to help you learn Python:
  - run_python: Execute small Python snippets safely
  - list_lessons: Show available lessons from hello.py
  - read_file: Read any file in this project

Setup:
  pip install "mcp[cli]"
  python mcp_server.py
"""

import subprocess
import sys
from pathlib import Path
from mcp.server.fastmcp import FastMCP

PROJECT_DIR = Path(__file__).parent.resolve()

mcp = FastMCP(
    "first-time-coding",
    instructions="A coding playground server. Use these tools to help beginners learn Python.",
)


@mcp.tool()
def run_python(code: str) -> str:
    """Run a small Python code snippet and return its output. Use for teaching and experimentation."""
    try:
        result = subprocess.run(
            [sys.executable, "-c", code],
            capture_output=True,
            text=True,
            timeout=10,
            cwd=str(PROJECT_DIR),
        )
        output = result.stdout
        if result.stderr:
            output += "\n[stderr]\n" + result.stderr
        return output.strip() or "(no output)"
    except subprocess.TimeoutExpired:
        return "Error: Code took too long to run (10 second limit)."


@mcp.tool()
def list_lessons() -> str:
    """List the available lessons in hello.py."""
    hello = PROJECT_DIR / "hello.py"
    if not hello.exists():
        return "hello.py not found."
    lessons = []
    for line in hello.read_text().splitlines():
        if line.strip().startswith("# ----- LESSON") or line.strip().startswith("# ----- YOUR TURN"):
            lessons.append(line.strip().strip("# -").strip())
    return "\n".join(lessons) if lessons else "No lessons found."


@mcp.tool()
def read_file(filename: str) -> str:
    """Read a file from the project directory. Only files inside the project are accessible."""
    target = (PROJECT_DIR / filename).resolve()
    if not str(target).startswith(str(PROJECT_DIR)):
        return "Error: Access denied. Only project files are readable."
    if not target.is_file():
        return f"Error: '{filename}' not found."
    return target.read_text()


if __name__ == "__main__":
    mcp.run()
