"""`python -m outlook_reader_mcp`: the MCP server over stdio (entrypoint.main). This is the command Project Analyzer's
mcp_entry gives Claude (plugin.json `mcp_server.module`)."""

import sys

from .entrypoint import main

sys.exit(main())
