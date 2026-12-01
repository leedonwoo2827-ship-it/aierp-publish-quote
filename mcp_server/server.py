"""이 솔루션의 MCP 서버 (stdio).

공통 도구(core/tools_common.py) + 업무 도구(domain/tools.py 의 TOOLS)를 그대로 내놓는다.
Claude Code · Codex · Claude Desktop 어디에 꽂아도 같은 도구가 보인다.
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from mcp.server.mcpserver import MCPServer  # noqa: E402

from core.config import load_config  # noqa: E402
from core.tools_common import COMMON_TOOLS  # noqa: E402
from domain.tools import TOOLS as DOMAIN_TOOLS  # noqa: E402

cfg = load_config()
server = MCPServer(
    name="erp",
    title=cfg.get("title", "AI ERP"),
    instructions=cfg.get("mcp_instructions", "업무 대장(엑셀)을 읽고 계산하는 도구입니다. 숫자는 반드시 도구 결과를 쓰세요."),
)
for fn in COMMON_TOOLS + DOMAIN_TOOLS:
    server.add_tool(fn)

if __name__ == "__main__":
    server.run("stdio")
