"""공식 MCP Python SDK Streamable HTTP 클라이언트로 labtrace /mcp 엔드포인트를 검증한다.
사용: <mcp가 설치된 python> mcp_http_interop_client.py <mcp_url> [api_key]
"""
import asyncio
import json
import sys

from mcp import ClientSession
from mcp.client.streamable_http import create_mcp_http_client, streamable_http_client


async def run_handshake(url: str, headers: dict | None = None) -> dict:
    out = {}
    async with create_mcp_http_client(headers=headers) as http_client:
        async with streamable_http_client(url, http_client=http_client) as streams:
            read, write = streams[:2]
            async with ClientSession(read, write) as s:
                init = await s.initialize()
                out["protocol"] = init.protocol_version
                out["server"] = init.server_info.name
                tools = await s.list_tools()
                out["tools"] = sorted(t.name for t in tools.tools)
                out["all_read_only"] = all(t.annotations and t.annotations.read_only_hint for t in tools.tools)
                r1 = await s.call_tool("find", {"query": "프로브 교체"})
                out["find_ok"] = (not r1.is_error) and ("실험노트_한천겔_20261118.pdf" in r1.content[0].text)
                r2 = await s.call_tool("where_to_fix", {"row": "m2"})
                out["where_ok"] = (not r2.is_error) and ("〔직접〕" in r2.content[0].text)
                r3 = await s.call_tool(
                    "preview_correction",
                    {"version": "v1", "set": [{"row": "m2", "field": "batch_id", "value": "A1"}]},
                )
                out["preview_flagged"] = r3.structured_content["flagged"] if r3.structured_content else []
                r4 = await s.call_tool("brief_experiment", {"experiment": "cookie"})
                out["brief_exp_ok"] = (not r4.is_error) and ("쿠키 경도 비교" in r4.content[0].text)
                r5 = await s.call_tool("brief_schedule", {"week": "this"})
                out["brief_sched_ok"] = (not r5.is_error) and ("2026-12-07" in r5.content[0].text)
    # 2026-07-28 modern server/discover 검증
    async with create_mcp_http_client(headers=headers) as http_client:
        async with streamable_http_client(url, http_client=http_client) as streams:
            read, write = streams[:2]
            async with ClientSession(read, write) as s:
                disc = await s.discover()
                out["discover_versions"] = disc.supported_versions
                tools2 = await s.list_tools()
                out["discover_tools_count"] = len(tools2.tools)
    return out


async def main():
    url = sys.argv[1]
    key = sys.argv[2] if len(sys.argv) > 2 else None
    headers = {"x-api-key": key} if key else None
    res = await run_handshake(url, headers=headers)
    print(json.dumps(res, ensure_ascii=False))


if __name__ == "__main__":
    asyncio.run(main())
