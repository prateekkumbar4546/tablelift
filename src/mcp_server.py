"""Local stdio MCP server for development/testing.

Run from the project root:
    .venv/bin/python -m src.mcp_server

For production the FastAPI app (src/main.py) mounts the same tool over
streamable HTTP at /mcp, that is what the ChatGPT plugin talks to.
"""
from .pdf_tool import mcp

if __name__ == "__main__":
    mcp.run()
