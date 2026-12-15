"""Interactive MCP client. Enter tool name and optional JSON arguments."""
import asyncio, json, sys
from pathlib import Path
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

async def run(check=False):
    import os
    params = StdioServerParameters(env={k:os.environ[k] for k in ("HOME","PATH","MATERIALS_APP") if k in os.environ},command=sys.executable,args=[str(Path(__file__).with_name("server.py"))])
    async with stdio_client(params) as streams, ClientSession(*streams) as session:
        await session.initialize()
        tools=(await session.list_tools()).tools
        for t in tools:
            print(t.name,t.description,t.inputSchema["properties"],flush=True)
        async def call(name,args,error=False):
            result=await session.call_tool(name,args)
            if result.isError != error:
                raise RuntimeError(result.content)
            return (result.structuredContent or json.loads(result.content[0].text)) if not error else None
        if check:
            assert len(tools)==3
            assert (await call("catalog",{}))["synthetic"]
            for g,expected in [("DP980","B3"),("DP780","B1")]:
                rows=(await call("rank_suppliers",{"grade":g}))["ranking"]
                assert len(rows)==3 and [e["sample"] for r in rows for e in r["exceptions"]]==[expected]
                assert rows==sorted(rows,key=lambda r:-r["quality_index"])
            assert (await call("compare_grades",{"supplier":"Atlas"}))["summaries"][1]["TS (MPa) Mean"]==1000
            await call("rank_suppliers",{"grade":"DP999"},True)
            await call("compare_grades",{"supplier":"../private"},True)
            print("PASS: discovery, synthetic flag, both rankings, exceptions, mean, invalid inputs")
            return
        while True:
            line=await asyncio.to_thread(sys.stdin.readline)
            if not line.strip() or line.strip()=="quit":break
            name,_,args=line.strip().partition(" ")
            res=await session.call_tool(name,json.loads(args or "{}"))
            print(json.dumps(res.structuredContent or json.loads(res.content[0].text)) if not res.isError else res.content[0].text,flush=True)
if __name__=="__main__":
    asyncio.run(run("--test" in sys.argv))
