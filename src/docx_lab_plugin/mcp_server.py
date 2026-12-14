"""MCP stdio server exposing docx-lab-plugin to AI agents (3 tools: inspect / edit / create)."""

from __future__ import annotations

import json
from typing import Any

try:
    from mcp.server.fastmcp import FastMCP
except ModuleNotFoundError:  # mcp >= 2.0 renamed FastMCP -> MCPServer
    from mcp.server.mcpserver import MCPServer as FastMCP

from docx_lab_plugin import __version__, create_docx, edit_docx, inspect_docx

try:
    mcp = FastMCP("docx-lab-plugin", version=__version__)
except TypeError:  # older mcp 1.x FastMCP without a version kwarg
    mcp = FastMCP("docx-lab-plugin")


def _json(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, indent=1, default=str)


def _load(raw: Any, name: str) -> Any:
    if isinstance(raw, (dict, list)):
        return raw
    try:
        return json.loads(raw)
    except (TypeError, json.JSONDecodeError) as exc:
        raise ValueError(f"{name} is not valid JSON: {exc}") from exc


@mcp.tool()
def inspect_docx_structure(docx_path: str, max_items: int = 400) -> str:
    """Read a .docx: page setup, default fonts, outline and form slots.

    Use the returned indices in edit_docx locators:
    `{"p": n}` -> {"paragraph_index": n}; `{"table": n}` -> table index for set_cell /
    add_table_row; `heading` marks heading paragraphs; `form` lists template cover
    blanks and table sections that `fill_form` can fill.
    """
    return _json(inspect_docx(docx_path, max_items=max_items))


@mcp.tool()
def edit_docx_file(
    input_path: str,
    operations_json: str,
    output_path: str = "",
    overwrite: bool = False,
) -> str:
    """Modify an existing .docx while keeping its formatting (new text copies nearby styles).

    operations_json: JSON array, applied in order (all-or-nothing):
      {"op":"replace_text","find":"旧","replace":"新","regex":false,"count":0,"scope":"all|body|headers_footers"}
      {"op":"insert","after"|"before":LOC,"blocks":[...]}  or  {"op":"insert","section_end":{"heading":"二、方法"},"blocks":[...]}
        or {"op":"insert","at":"end","blocks":[...]}; optional "like":LOC to copy formatting from
      {"op":"replace_paragraph","target":LOC,"text":"..."}  or  {...,"blocks":[...]}
      {"op":"delete","target":LOC,"through":LOC?}
      {"op":"set_cell","table":0,"row":1,"col":2,"text":"..."|"blocks":[...],"mode":"replace|append"}
      {"op":"add_table_row","table":0,"values":["a","b"],"after_row":-1}
      {"op":"delete_table_row","table":0,"row":3}
      {"op":"fill_form","cover_fields":{"姓名":"张三"},"sections":{"实验步骤":[blocks]}}
    LOC: "text contained" | {"text":"..","match":"contains|exact|startswith|regex","occurrence":1}
         | {"heading":".."} | {"paragraph_index":n} | {"table_index":n}
    Blocks: {"type":"heading","text":"..","level":1} | {"type":"paragraph","text":"支持 **加粗**","align":"center"}
         | {"type":"bullet_list"|"numbered_list","items":["a",{"text":"b","items":["b1"]}]}
         | {"type":"table","rows":[["表头1","表头2"],["a","b"]],"header":true,"col_widths_cm":[3,5]}
         | {"type":"image","path":"a.png","caption":"图1 ..","width_cm":12} | {"type":"code","text":".."}
         | {"type":"subheading","text":".."} | {"type":"page_break"}
    output_path defaults to <name>_edited.docx; writing over the input needs overwrite=true.
    """
    ops = _load(operations_json, "operations_json")
    return _json(edit_docx(input_path, ops, output_path or None, overwrite=overwrite))


@mcp.tool()
def create_docx_file(spec_json: str, output_path: str, overwrite: bool = False) -> str:
    """Create a new .docx from a JSON spec (opens cleanly in Word and WPS).

    spec_json: {
      "page": {"size":"A4","orientation":"portrait","margins_cm":{"top":2.54,"bottom":2.54,"left":3.18,"right":3.18}},
      "font": {"east_asia":"宋体","latin":"Times New Roman","size_pt":12,"line_spacing":1.5,"first_line_indent":true},
      "heading_font": {"east_asia":"黑体"},
      "header": "页眉", "page_numbers": "第 {PAGE} 页 / 共 {NUMPAGES} 页",
      "properties": {"title":"..","author":".."},
      "blocks": [ {"type":"title","text":".."}, {"type":"heading","text":"一、..","level":1}, ... ]
    }
    Block types are the same as in edit_docx_file. Relative image paths resolve against the
    current working directory; prefer absolute paths.
    """
    spec = _load(spec_json, "spec_json")
    return _json(create_docx(spec, output_path, overwrite=overwrite))


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
