"""Prueba end-to-end: levanta el servidor por stdio y lo usa como lo haría Claude."""

import asyncio
import json
import os
import sys

import ezdxf
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


def _is_error(result):
    return getattr(result, "is_error", None) or getattr(result, "isError", False)


def _payload(result):
    assert not _is_error(result), result.content
    return json.loads(result.content[0].text)


async def _run(tmp_path):
    out = tmp_path / "casa.dxf"
    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "autocad_mcp"],
        env={**os.environ, "AUTOCAD_MCP_BACKEND": "dxf", "AUTOCAD_MCP_DXF_PATH": str(out)},
    )
    async with stdio_client(params) as (read, write):
        async with ClientSession(read, write) as s:
            await s.initialize()
            names = {t.name for t in (await s.list_tools()).tools}
            assert {"draw_line", "draw_rectangle", "add_dimension", "save_drawing", "send_command"} <= names

            await s.call_tool("create_layer", {"name": "MUROS", "color": 1})
            h = _payload(await s.call_tool("draw_rectangle", {"corner1": [0, 0], "corner2": [8, 6], "layer": "MUROS"}))
            await s.call_tool("add_dimension", {"p1": [0, 0], "p2": [8, 0], "offset": -1})
            info = _payload(await s.call_tool("drawing_info", {}))
            assert info["entity_count"] == 2
            ent = _payload(await s.call_tool("get_entity", {"handle": h["handle"]}))
            assert ent["layer"] == "MUROS"

            bad = await s.call_tool("send_command", {"command": "_LINE"})
            assert _is_error(bad)

            await s.call_tool("save_drawing", {})
    assert ezdxf.readfile(out).modelspace().query("LWPOLYLINE")


def test_stdio_end_to_end(tmp_path):
    asyncio.run(_run(tmp_path))
