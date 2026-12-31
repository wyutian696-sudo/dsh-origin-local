"""Minimal single-threaded MCP server that drives Origin through originpro.

Why this exists: the community bridge runs COM calls on worker threads, and Origin's
COM is apartment-threaded, so page creation returns None there. Everything here runs
on the main thread, which is the configuration that was verified to work on this box.
"""
import base64
import io
import json
import os
import sys
import traceback

SERVER_NAME = "origin-local"
SERVER_VERSION = "1.0.0"
PROTOCOL = "2025-06-18"

WKS = {}
GRP = {}
_ready = False


def log(msg):
    sys.stderr.write("[origin-local] %s\n" % msg)
    sys.stderr.flush()


def ensure_app():
    global _ready
    if _ready:
        import originpro as op
        return op
    import ctypes
    # The DSH sandbox may point TEMP at a directory Origin cannot write to. Origin
    # creates temp files while building a new page and silently returns None when
    # that fails, so point TEMP/TMP at a writable folder next to this script.
    # Set ORIGIN_MCP_TEMP to override.
    scratch = os.environ.get("ORIGIN_MCP_TEMP") or os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "origin-temp")
    os.makedirs(scratch, exist_ok=True)
    os.environ["TEMP"] = scratch
    os.environ["TMP"] = scratch
    try:
        ctypes.windll.kernel32.AllocConsole()
    except Exception:
        pass

    import originpro as op
    op.set_show(True)   # keep the Origin window visible so you can watch it draw
    op.new()
    _ready = True
    return op


def tool_status():
    op = ensure_app()
    pages = []
    try:
        for g in op.graph_list():
            pages.append({"kind": "graph", "name": g})
    except Exception:
        pass
    return {"ok": True, "connected": True,
            "python": sys.executable,
            "origin_path": op.path(),
            "worksheets": sorted(WKS),
            "graphs": sorted(GRP),
            "open_graphs": pages}


def tool_write(columns=None, book_name="", **_):
    if not isinstance(columns, dict) or not columns:
        raise ValueError("columns 必须是非空对象：{列名: [数值...]}；第一列作 X")
    lengths = {len(v) for v in columns.values()}
    if len(lengths) > 1:
        raise ValueError("各列长度不一致：%s" % sorted(lengths))
    op = ensure_app()
    ws = op.new_sheet(lname=book_name or "")
    for i, (name, vals) in enumerate(columns.items()):
        axis = "X" if i == 0 else "Y"
        ws.from_list(i, [float(v) for v in vals], str(name), axis=axis)
    handle = "ws%d" % (len(WKS) + 1)
    WKS[handle] = ws
    return {"ok": True, "worksheet": handle, "page": str(ws), "rows": int(ws.rows),
            "columns": list(columns)}


def tool_plot(worksheet="", x=None, y=None, plot_type="line", title="", **_):
    op = ensure_app()
    ws = WKS.get(worksheet)
    if ws is None:
        raise ValueError("未知 worksheet 句柄 %r；先 origin_write" % (worksheet,))
    ncol = int(ws.cols)
    xi = 0 if x is None else int(x)
    ys = [int(v) for v in y] if isinstance(y, (list, tuple)) else ([int(y)] if y is not None else list(range(1, ncol)))
    tpl = {"line": "line", "line_symbol": "linesymb", "scatter": "scatter", "column": "column"}.get(plot_type, "line")
    gp = op.new_graph(template=tpl)
    lay = gp[0]
    made = []
    for col in ys:
        pl = lay.add_plot(ws, col, xi)
        if pl is not None:
            made.append(col)
    lay.rescale()
    handle = "g%d" % (len(GRP) + 1)
    GRP[handle] = {"graph": gp, "layer": lay, "plots": made, "ws": worksheet}
    return {"ok": True, "graph": handle, "page": str(gp), "series": made}


def tool_addplot(graph="", worksheet="", x=None, y=None, plot_type="line", **_):
    """Append plots from another worksheet onto an existing graph's layer."""
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    ws = WKS.get(worksheet)
    if ws is None:
        raise ValueError("未知 worksheet 句柄 %r" % (worksheet,))
    xi = 0 if x is None else int(x)
    ys = [int(v) for v in y] if isinstance(y, (list, tuple)) else ([int(y)] if y is not None else [1])
    lay = entry["layer"]
    added = []
    for col in ys:
        try:
            pl = lay.add_plot(ws, col, xi)
        except Exception as exc:
            raise ValueError("追加曲线失败: %s" % str(exc)[:150])
        if pl is not None:
            added.append(col)
    entry.setdefault("extra", []).extend(added)
    return {"ok": True, "graph": graph, "added": added, "plot_type": plot_type}


def tool_adopt(name="", **_):
    """Re-register an existing Origin graph (after a server restart) so it can be styled/exported."""
    op = ensure_app()
    gp = op.find_graph(name)
    if isinstance(gp, (list, tuple)):
        gp = gp[0] if gp else None
    if gp is None:
        raise ValueError("找不到图 %r" % (name,))
    handle = "g%d" % (len(GRP) + 1)
    entry = {"graph": gp, "layer": gp[0], "plots": [], "ws": ""}
    if len(gp) >= 2:
        entry["layer2"] = gp[1]
    GRP[handle] = entry
    return {"ok": True, "graph": handle, "page": str(gp), "layers": len(gp)}


def tool_plot2y(worksheet="", x=None, left=None, right=None, title="", **_):
    """TG + DTG style double-Y graph: left series on layer 1, right series on layer 2."""
    op = ensure_app()
    ws = WKS.get(worksheet)
    if ws is None:
        raise ValueError("未知 worksheet 句柄 %r" % (worksheet,))
    xi = 0 if x is None else int(x)
    li = 1 if left is None else int(left)
    ri = 2 if right is None else int(right)
    gp = None
    last = None
    for tpl in ("doubley", "double_y", "DOUBLE_Y"):
        try:
            gp = op.new_graph(template=tpl)
            if gp is not None and len(gp) >= 2:
                break
            gp = None
        except Exception as exc:
            last = exc
    if gp is None:
        raise ValueError("建双 Y 图失败：%r" % (last,))
    l1, l2 = gp[0], gp[1]
    l1.add_plot(ws, li, xi)
    l2.add_plot(ws, ri, xi)
    l1.rescale()
    l2.rescale()
    handle = "g%d" % (len(GRP) + 1)
    GRP[handle] = {"graph": gp, "layer": l1, "layer2": l2, "plots": [li], "extra": [ri], "ws": worksheet}
    return {"ok": True, "graph": handle, "page": str(gp), "layers": len(gp),
            "left": li, "right": ri}


def tool_fill(graph="", index=1, fill_type=9, color=24, **_):
    """Fill the area under a plot (type 9 = fill to the next data plot)."""
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    lay = entry["layer"]
    plots = lay.plot_list()
    i = int(index)
    if i < 1 or i > len(plots):
        raise ValueError("plot 序号超出范围：共 %d 条" % len(plots))
    plots[i - 1].set_fill_area(above=int(color), type=int(fill_type))
    return {"ok": True, "index": i, "type": int(fill_type), "color": int(color),
            "plots": len(plots)}


def tool_xfunc(worksheet="", script="", read=None, **_):
    """Activate a worksheet, run LabTalk/X-Function inside Origin, read back variables."""
    op = ensure_app()
    ws = WKS.get(worksheet)
    if ws is None:
        raise ValueError("未知 worksheet 句柄 %r" % (worksheet,))
    ws.activate()
    res = op.lt_exec(script)
    values = {}
    for name in (read or []):
        got = None
        try:
            got = op.lt_float(name)
        except Exception:
            pass
        if got is None or (isinstance(got, float) and got != got):   # NaN -> try string
            try:
                got = op.get_lt_str(name)
            except Exception as exc:
                got = "unreadable: %s" % str(exc)[:80]
        values[name] = got
    return {"ok": True, "cols": int(ws.cols), "rows": int(ws.rows),
            "result": str(res), "values": values}


def tool_addlines(graph="", lines=None, **_):
    """Draw several straight line objects in one call (data coords)."""
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    lay = entry["layer"]
    made = 0
    for it in (lines or []):
        obj = lay.add_line(float(it["x1"]), float(it["y1"]), float(it["x2"]), float(it["y2"]))
        if obj is not None:
            made += 1
    return {"ok": True, "graph": graph, "made": made}


def tool_label(graph="", labels=None, **_):
    """Add text labels at data coordinates (left-top anchored)."""
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    lay = entry["layer"]
    added = []
    for it in (labels or []):
        lab = lay.add_label(str(it["text"]), float(it["x"]), float(it["y"]))
        if lab is not None:
            added.append(str(it["text"]))
    return {"ok": True, "graph": graph, "added": added}


def tool_addline(graph="", x1=0.0, y1=0.0, x2=1.0, y2=1.0, **_):
    """Draw a straight line object on the layer using data coordinates."""
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    lay = entry["layer"]
    obj = lay.add_line(float(x1), float(y1), float(x2), float(y2))
    if obj is None:
        raise ValueError("add_line 没有返回对象")
    return {"ok": True, "graph": graph,
            "from": [float(x1), float(y1)], "to": [float(x2), float(y2)]}


def tool_setplot(graph="", index=1, prop="", value=0, **_):
    """Set a numeric Origin plot property, e.g. prop='connect' value=1 (line)."""
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    lay = entry["layer"]
    plots = lay.plot_list()
    i = int(index)
    if i < 1 or i > len(plots):
        raise ValueError("plot 序号超出范围：共 %d 条" % len(plots))
    p = plots[i - 1]
    p.set_int(prop, value)
    try:
        back = p.get_int(prop)
    except Exception as exc:
        back = "read-failed: %s" % str(exc)[:60]
    return {"ok": True, "plots": len(plots), "index": i, "prop": prop,
            "value": value, "readback": back}


def tool_style(graph="", x_title=None, y_title=None, xlim=None, ylim=None,
               colors=None, line_width=None, symbol_kind=None, symbol_size=None,
               y2_title=None, y2_lim=None, y2_colors=None, **_):
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    lay = entry["layer"]
    lay2 = entry.get("layer2")
    done, failed = [], []
    if x_title is not None:
        try:
            lay.axis("x").title = x_title
            done.append("x_title")
        except Exception as e:
            failed.append("x_title: %s" % str(e)[:60])
    if y_title is not None:
        try:
            lay.axis("y").title = y_title
            done.append("y_title")
        except Exception as e:
            failed.append("y_title: %s" % str(e)[:60])
    if xlim is not None:
        lay.set_xlim(float(xlim[0]), float(xlim[1]))
        done.append("xlim")
    if ylim is not None:
        lay.set_ylim(float(ylim[0]), float(ylim[1]))
        done.append("ylim")
    if colors:
        for plot_obj, col in zip(lay.plot_list(), colors):
            try:
                plot_obj.color = col
            except Exception as e:
                failed.append("color %s: %s" % (col, str(e)[:40]))
        done.append("colors")
    all_plots = list(lay.plot_list())
    if lay2 is not None:
        all_plots += list(lay2.plot_list())
    if symbol_kind is not None:
        for plot_obj in all_plots:
            try:
                plot_obj.symbol_kind = int(symbol_kind)
            except Exception as e:
                failed.append("symbol_kind: %s" % str(e)[:40])
        done.append("symbol_kind")
    if symbol_size is not None:
        for plot_obj in all_plots:
            try:
                plot_obj.symbol_size = float(symbol_size)
            except Exception as e:
                failed.append("symbol_size: %s" % str(e)[:40])
        done.append("symbol_size")
    if line_width is not None:
        for plot_obj in all_plots:
            try:
                plot_obj.set_int("line.width", float(line_width))
            except Exception as e:
                failed.append("line_width: %s" % str(e)[:40])
        done.append("line_width")
    if lay2 is not None:
        if y2_title is not None:
            try:
                lay2.axis("y").title = y2_title
                done.append("y2_title")
            except Exception as e:
                failed.append("y2_title: %s" % str(e)[:60])
        if y2_lim is not None:
            try:
                lay2.set_ylim(float(y2_lim[0]), float(y2_lim[1]))
                done.append("y2_lim")
            except Exception as e:
                failed.append("y2_lim: %s" % str(e)[:60])
        if y2_colors:
            for plot_obj, col in zip(lay2.plot_list(), y2_colors):
                try:
                    plot_obj.color = col
                except Exception as e:
                    failed.append("y2 color %s: %s" % (col, str(e)[:40]))
            done.append("y2_colors")
    return {"ok": True, "applied": done, "failed": failed}


def tool_export(graph="", path="", width=None, **_):
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    out = os.path.abspath(path)
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    entry["graph"].save_fig(out)
    size = os.path.getsize(out) if os.path.exists(out) else 0
    return {"ok": bool(size), "path": out, "bytes": size}


def tool_view(graph="", width=900, **_):
    entry = GRP.get(graph)
    if entry is None:
        raise ValueError("未知 graph 句柄 %r" % (graph,))
    tmp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_view.png")
    entry["graph"].save_fig(tmp)
    data = base64.b64encode(open(tmp, "rb").read()).decode("ascii")
    return {"__image__": data, "path": tmp}


def tool_import(path="", book_name="", **_):
    import csv
    src = os.path.abspath(path)
    if not os.path.exists(src):
        raise ValueError("文件不存在: %s" % src)
    delim = "\t" if src.lower().endswith((".tsv", ".txt")) else ","
    with io.open(src, "r", encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.reader(f, delimiter=delim) if r and any(c.strip() for c in r)]
    if len(rows) < 2:
        raise ValueError("文件里没有数据行")
    headers = [h.strip() or ("col%d" % i) for i, h in enumerate(rows[0])]
    body = rows[1:]
    op = ensure_app()
    ws = op.new_sheet(lname=book_name or "")
    for ci, name in enumerate(headers):
        vals = []
        for r in body:
            cell = r[ci] if ci < len(r) else ""
            try:
                vals.append(float(cell))
            except (TypeError, ValueError):
                vals.append(float("nan"))
        ws.from_list(ci, vals, name, axis=("X" if ci == 0 else "Y"))
    handle = "ws%d" % (len(WKS) + 1)
    WKS[handle] = ws
    return {"ok": True, "worksheet": handle, "page": str(ws), "rows": int(ws.rows), "columns": headers}


def tool_labtalk(script="", **_):
    op = ensure_app()
    try:
        out = op.lt_exec(script)
    except Exception as exc:
        raise ValueError("LabTalk 执行失败: %s" % str(exc)[:200])
    return {"ok": True, "script": script, "result": str(out)}


TOOLS = {
    "origin_status": {
        "fn": tool_status,
        "description": "检查是否连上本机 Origin，返回 Python、Origin 路径与已有句柄。任何绘图前先调它。",
        "schema": {"type": "object", "properties": {}, "additionalProperties": False},
    },
    "origin_write": {
        "fn": tool_write,
        "description": "用内联数据建工作表。columns={列名:[数值...]}，第一列作 X，其余作 Y。返回 worksheet 句柄。",
        "schema": {
            "type": "object",
            "properties": {
                "columns": {"type": "object", "description": "{列名: [数值...]}"},
                "book_name": {"type": "string", "description": "工作表名（可选）"},
            },
            "required": ["columns"],
            "additionalProperties": False,
        },
    },
    "origin_import": {
        "fn": tool_import,
        "description": "导入本地 .csv/.tsv，第一行作列名、第一列作 X。返回 worksheet 句柄。",
        "schema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "数据文件绝对路径"},
                "book_name": {"type": "string"},
            },
            "required": ["path"],
            "additionalProperties": False,
        },
    },
    "origin_labtalk": {
        "fn": tool_labtalk,
        "description": "执行一段 LabTalk 脚本，用于改字体、去掉下划线、调图例等 originpro 没暴露的属性。",
        "schema": {
            "type": "object",
            "properties": {"script": {"type": "string"}},
            "required": ["script"],
            "additionalProperties": False,
        },
    },
    "origin_fill": {
        "fn": tool_fill,
        "description": "给某条曲线填充面积（type=9 表示填充到相邻的下一条曲线），用于标出峰面积。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "index": {"type": "integer", "description": "第几条曲线，从 1 起"},
                "fill_type": {"type": "integer", "description": "9 = 填充到下一条曲线"},
                "color": {"type": "integer", "description": "Origin 颜色索引，24 为浅蓝"},
            },
            "required": ["graph", "index"],
            "additionalProperties": False,
        },
    },
    "origin_xfunc": {
        "fn": tool_xfunc,
        "description": "在工作表上执行 Origin 的 X-Function（如 differentiate、integrate），并可读回结果变量。",
        "schema": {
            "type": "object",
            "properties": {
                "worksheet": {"type": "string"},
                "script": {"type": "string", "description": "LabTalk 脚本，例如 differentiate iy:=Col(2) oy:=Col(4);"},
                "read": {"type": "array", "items": {"type": "string"}, "description": "要读回的 LabTalk 变量名"},
            },
            "required": ["worksheet", "script"],
            "additionalProperties": False,
        },
    },
    "origin_addlines": {
        "fn": tool_addlines,
        "description": "一次画多条直线（数据坐标），用于峰区间的竖直标线和切线小段。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "lines": {"type": "array", "items": {"type": "object"}},
            },
            "required": ["graph", "lines"],
            "additionalProperties": False,
        },
    },
    "origin_label": {
        "fn": tool_label,
        "description": "在数据坐标处加文字标签（如峰起点/终点的温度数字）。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "labels": {"type": "array", "items": {"type": "object"}},
            },
            "required": ["graph", "labels"],
            "additionalProperties": False,
        },
    },
    "origin_addline": {
        "fn": tool_addline,
        "description": "在图上按数据坐标画一条直线（用于叠加拟合线，不受曲线模板限制）。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "x1": {"type": "number"}, "y1": {"type": "number"},
                "x2": {"type": "number"}, "y2": {"type": "number"},
            },
            "required": ["graph", "x1", "y1", "x2", "y2"],
            "additionalProperties": False,
        },
    },
    "origin_setplot": {
        "fn": tool_setplot,
        "description": "直接设某条曲线的数值属性（如 connect=1 连成线、symbol.kind=0 去掉符号）。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "index": {"type": "integer", "description": "第几条曲线，从 1 起"},
                "prop": {"type": "string"},
                "value": {"type": "number"},
            },
            "required": ["graph", "index", "prop", "value"],
            "additionalProperties": False,
        },
    },
    "origin_addplot": {
        "fn": tool_addplot,
        "description": "把另一张工作表的列追加到已有图上（比如在散点上叠一条拟合直线）。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "worksheet": {"type": "string"},
                "x": {"type": "integer"},
                "y": {"type": "array", "items": {"type": "integer"}},
                "plot_type": {"type": "string", "enum": ["line", "line_symbol", "scatter", "column"]},
            },
            "required": ["graph", "worksheet"],
            "additionalProperties": False,
        },
    },
    "origin_adopt": {
        "fn": tool_adopt,
        "description": "接管一个已存在的 Origin 图（按窗口名，如 Graph2），返回句柄供后续操作。",
        "schema": {
            "type": "object",
            "properties": {"name": {"type": "string"}},
            "required": ["name"],
            "additionalProperties": False,
        },
    },
    "origin_plot2y": {
        "fn": tool_plot2y,
        "description": "建双 Y 轴图：左轴放一条曲线、右轴放另一条（TG 与 DTG 同图的标准做法）。",
        "schema": {
            "type": "object",
            "properties": {
                "worksheet": {"type": "string"},
                "x": {"type": "integer", "description": "X 列号（0 起）"},
                "left": {"type": "integer", "description": "左轴 Y 列号"},
                "right": {"type": "integer", "description": "右轴 Y 列号"},
            },
            "required": ["worksheet", "left", "right"],
            "additionalProperties": False,
        },
    },
    "origin_plot": {
        "fn": tool_plot,
        "description": "对工作表建图。plot_type: line / line_symbol / scatter / column。返回 graph 句柄。",
        "schema": {
            "type": "object",
            "properties": {
                "worksheet": {"type": "string"},
                "x": {"type": "integer", "description": "X 列号（0 起，默认 0）"},
                "y": {"type": "array", "items": {"type": "integer"}, "description": "Y 列号列表"},
                "plot_type": {"type": "string", "enum": ["line", "line_symbol", "scatter", "column"]},
                "title": {"type": "string"},
            },
            "required": ["worksheet"],
            "additionalProperties": False,
        },
    },
    "origin_style": {
        "fn": tool_style,
        "description": "改图：轴标题、坐标范围、每条曲线颜色、符号形状与大小。",
        "schema": {
            "type": "object",
            "properties": {
                "graph": {"type": "string"},
                "x_title": {"type": "string"},
                "y_title": {"type": "string"},
                "xlim": {"type": "array", "items": {"type": "number"}},
                "ylim": {"type": "array", "items": {"type": "number"}},
                "colors": {"type": "array", "items": {"type": "string"}, "description": "如 ['#C0392B','#2E86C1']"},
                "line_width": {"type": "number"},
                "symbol_kind": {"type": "integer"},
                "symbol_size": {"type": "number"},
            },
            "required": ["graph"],
            "additionalProperties": False,
        },
    },
    "origin_export": {
        "fn": tool_export,
        "description": "把图导出为 PNG，返回绝对路径与字节数。",
        "schema": {
            "type": "object",
            "properties": {"graph": {"type": "string"}, "path": {"type": "string"}, "width": {"type": "integer"}},
            "required": ["graph", "path"],
            "additionalProperties": False,
        },
    },
    "origin_view": {
        "fn": tool_view,
        "description": "把图渲染成图片直接回传，用来肉眼确认效果。",
        "schema": {
            "type": "object",
            "properties": {"graph": {"type": "string"}, "width": {"type": "integer"}},
            "required": ["graph"],
            "additionalProperties": False,
        },
    },
}


def reply(msg_id, result=None, error=None):
    out = {"jsonrpc": "2.0", "id": msg_id}
    if error is not None:
        out["error"] = error
    else:
        out["result"] = result
    sys.stdout.write(json.dumps(out, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def handle(msg):
    method = msg.get("method")
    msg_id = msg.get("id")
    if method == "initialize":
        reply(msg_id, {"protocolVersion": PROTOCOL,
                       "capabilities": {"tools": {"listChanged": False}},
                       "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION}})
    elif method in ("notifications/initialized", "initialized"):
        return
    elif method == "ping":
        reply(msg_id, {})
    elif method == "tools/list":
        reply(msg_id, {"tools": [
            {"name": n, "description": t["description"], "inputSchema": t["schema"]}
            for n, t in TOOLS.items()]})
    elif method == "tools/call":
        params = msg.get("params") or {}
        name = params.get("name")
        args = params.get("arguments") or {}
        tool = TOOLS.get(name)
        if tool is None:
            reply(msg_id, error={"code": -32602, "message": "unknown tool %r" % (name,)})
            return
        try:
            result = tool["fn"](**args)
            if isinstance(result, dict) and "__image__" in result:
                reply(msg_id, {"content": [
                    {"type": "image", "data": result["__image__"], "mimeType": "image/png"}]})
            else:
                reply(msg_id, {"content": [{"type": "text", "text": json.dumps(result, ensure_ascii=False)}]})
        except Exception as exc:
            log(traceback.format_exc())
            reply(msg_id, {"content": [{"type": "text", "text": json.dumps(
                {"ok": False, "code": "tool_error", "message": str(exc)[:400]}, ensure_ascii=False)}],
                "isError": True})
    else:
        if msg_id is not None:
            reply(msg_id, error={"code": -32601, "message": "method not found: %s" % method})


def main():
    log("ready; python=%s" % sys.executable)
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except Exception:
            log("bad json: %r" % line[:120])
            continue
        try:
            handle(msg)
        except Exception:
            log(traceback.format_exc())
    log("stdin closed; exiting")
    # Origin COM teardown segfaults during interpreter shutdown (0xC0000005);
    # every response is already flushed, so skip finalisation entirely.
    sys.stdout.flush()
    os._exit(0)


if __name__ == "__main__":
    main()