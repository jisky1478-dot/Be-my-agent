"""공식 MCP Python SDK 클라이언트로 labtrace MCP 서버를 호출하는 상호운용 검사.
labtrace 자체는 이 SDK에 의존하지 않는다. 사용: <mcp가 설치된 python> mcp_interop_client.py <labtrace 루트> <home> [서버 인자...]
결과 요약을 JSON 한 줄로 stdout에 출력."""
import asyncio
import json
import sys

from mcp import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client


import os


async def main(root, home, extra):
    params = StdioServerParameters(command=sys.executable,
                                   args=["-m", "labtrace", "--home", home, "mcp-serve", *extra],
                                   cwd=root, env={**os.environ, "LABTRACE_NOW": "2026-12-07T10:00:00"})
    out = {}
    async with stdio_client(params) as streams:
        read, write = streams
        async with ClientSession(read, write) as s:
            init = await s.initialize()
            out["protocol"] = init.protocol_version
            out["server"] = init.server_info.name
            tools = await s.list_tools()
            out["tools"] = sorted(t.name for t in tools.tools)
            out["all_read_only"] = all(t.annotations and t.annotations.read_only_hint for t in tools.tools)
            r = await s.call_tool("find", {"query": "재확인"})
            out["find_text"] = r.content[0].text
            out["find_error"] = r.is_error
            r = await s.call_tool("where_to_fix", {"row": "m2"})
            out["where_text"] = r.content[0].text
            r = await s.call_tool("preview_correction", {"version": "v1", "set": [{"row": "m2", "field": "batch_id", "value": "A1"}]})
            out["preview_flagged"] = r.structured_content["flagged"] if r.structured_content else None
            r = await s.call_tool("brief_experiment", {"experiment": "gel"})
            out["gel_error"] = r.is_error
            out["gel_text"] = r.content[0].text
    print(json.dumps(out, ensure_ascii=False))


asyncio.run(main(sys.argv[1], sys.argv[2], sys.argv[3:]))
