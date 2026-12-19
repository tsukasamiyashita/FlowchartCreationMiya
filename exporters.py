import base64
from collections import deque
import html
import math
import re
import unicodedata
import urllib.parse
import uuid
import xml.etree.ElementTree as ET
import zlib

try:
    from PyQt6.QtCore import Qt, QRectF, QPointF, QMarginsF
    from PyQt6.QtGui import QPainter, QImage, QPageSize, QPageLayout
    from PyQt6.QtPrintSupport import QPrinter
    from PyQt6.QtSvg import QSvgGenerator
    from graphics import GRID_SIZE, NodeItem, EdgeItem
except ImportError:  # PyQt6 未導入の軽量テスト環境向けフォールバック
    GRID_SIZE = 20
    Qt = QRectF = QPointF = QMarginsF = None
    QPainter = QImage = QPageSize = QPageLayout = None
    QPrinter = QSvgGenerator = NodeItem = EdgeItem = None


def _snap(val: float) -> float:
    return round(val / GRID_SIZE) * GRID_SIZE


def compute_auto_layout(data: dict, direction: str = "vertical") -> dict:
    """
    循環グラフ（やり直しループ）や複数連結成分にも対応した高品質な自動階層レイアウト計算。
    各ノードの実際の幅・高さを考慮して絶対に重ならない座標辞書 {node_id: (x, y)} を返す。
    """
    import networkx as nx  # 遅延インポート（起動高速化）

    nodes = data.get("nodes", [])
    edges = data.get("edges", [])
    if not nodes:
        return {}

    node_map = {n["id"]: n for n in nodes}
    G = nx.DiGraph()
    for n in nodes:
        G.add_node(n["id"])
    for e in edges:
        if e["source"] in node_map and e["target"] in node_map and e["source"] != e["target"]:
            G.add_edge(e["source"], e["target"])

    gap_sibling = 60.0
    gap_layer = 80.0
    gap_component = 120.0

    components = list(nx.weakly_connected_components(G))
    # 元の位置の左上順に連結成分を並べる
    components.sort(
        key=lambda comp: (
            min(node_map[nid]["y"] for nid in comp),
            min(node_map[nid]["x"] for nid in comp),
        )
    )

    positions = {}
    comp_offset = 0.0

    for comp in components:
        sub = G.subgraph(comp)
        layers = {}

        if nx.is_directed_acyclic_graph(sub):
            # 非巡回グラフはトポロジカル最長距離で美しい階層を決定
            for nid in nx.topological_sort(sub):
                preds = list(sub.predecessors(nid))
                layers[nid] = 0 if not preds else max(layers[p] + 1 for p in preds)
        else:
            # ループを含むグラフは開始ノード（入次数最小・terminal優先）からのBFS距離で階層化
            min_in = min(sub.in_degree(nid) for nid in comp)
            roots = [nid for nid in comp if sub.in_degree(nid) == min_in]
            roots.sort(
                key=lambda nid: (
                    0 if node_map[nid]["type"] == "terminal" else 1,
                    node_map[nid]["y"],
                    node_map[nid]["x"],
                )
            )
            queue = []
            for r in roots:
                layers[r] = 0
                queue.append(r)

            head = 0
            while head < len(queue):
                curr = queue[head]
                head += 1
                for nxt in sub.successors(curr):
                    if nxt not in layers:
                        layers[nxt] = layers[curr] + 1
                        queue.append(nxt)

            # 到達不能ノードがあれば補完
            for nid in comp:
                if nid not in layers:
                    layers[nid] = 0

        # 階層ごとにグループ化
        layer_groups = {}
        for nid, lv in layers.items():
            layer_groups.setdefault(lv, []).append(nid)

        sorted_levels = sorted(layer_groups.keys())

        # 上層の重心（barycenter）を使って同一階層内の並び順を最適化（エッジ交差の軽減）
        order_index = {}
        for lv in sorted_levels:
            group = layer_groups[lv]
            if lv == sorted_levels[0]:
                group.sort(key=lambda nid: (node_map[nid]["x"], node_map[nid]["y"]))
            else:
                def barycenter_key(nid):
                    preds = [p for p in sub.predecessors(nid) if p in order_index]
                    if preds:
                        return (sum(order_index[p] for p in preds) / len(preds), node_map[nid]["x"])
                    return (float("inf"), node_map[nid]["x"])
                group.sort(key=barycenter_key)

            for idx, nid in enumerate(group):
                order_index[nid] = idx

        # 各層の実寸幅・高さを計算
        layer_spans = {}
        layer_thickness = {}
        for lv in sorted_levels:
            group = layer_groups[lv]
            if direction == "vertical":
                total_w = sum(node_map[nid].get("w", 100) for nid in group) + gap_sibling * max(0, len(group) - 1)
                max_h = max(node_map[nid].get("h", 50) for nid in group)
                layer_spans[lv] = total_w
                layer_thickness[lv] = max_h
            else:
                total_h = sum(node_map[nid].get("h", 50) for nid in group) + gap_sibling * max(0, len(group) - 1)
                max_w = max(node_map[nid].get("w", 100) for nid in group)
                layer_spans[lv] = total_h
                layer_thickness[lv] = max_w

        max_comp_span = max(layer_spans.values()) if layer_spans else 0.0
        comp_center = comp_offset + max_comp_span / 2.0

        cursor_depth = 0.0
        for lv in sorted_levels:
            group = layer_groups[lv]
            span = layer_spans[lv]
            thick = layer_thickness[lv]
            start_along = comp_center - span / 2.0
            cursor_along = start_along

            for nid in group:
                nw = float(node_map[nid].get("w", 100))
                nh = float(node_map[nid].get("h", 50))
                if direction == "vertical":
                    cx = _snap(cursor_along + nw / 2.0)
                    cy = _snap(cursor_depth + thick / 2.0)
                    cursor_along += nw + gap_sibling
                else:
                    cx = _snap(cursor_depth + thick / 2.0)
                    cy = _snap(cursor_along + nh / 2.0)
                    cursor_along += nh + gap_sibling
                positions[nid] = (cx, cy)

            cursor_depth += thick + gap_layer

        comp_offset += max_comp_span + gap_component

    # 全体が原点付近に収まるよう中央寄せ
    if positions:
        xs = [p[0] for p in positions.values()]
        ys = [p[1] for p in positions.values()]
        mid_x = _snap((min(xs) + max(xs)) / 2.0)
        mid_y = _snap((min(ys) + max(ys)) / 2.0)
        positions = {nid: (_snap(x - mid_x), _snap(y - mid_y)) for nid, (x, y) in positions.items()}

    return positions


def export_excel_spec(data: dict, path: str):
    """フローチャート構造を解析し、見やすく整形された手順書 Excel (.xlsx) を生成する"""
    import openpyxl  # 遅延インポート
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "フローチャート仕様書"

    type_labels = {
        "process": "処理",
        "decision": "分岐",
        "data": "データ",
        "terminal": "端子",
        "text": "テキスト",
    }

    headers = ["番号", "種別", "処理・内容", "次の手順（条件）", "図形ID"]
    header_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    header_font = Font(name="Meiryo", size=10, bold=True, color="1E3A8A")
    body_font = Font(name="Meiryo", size=10, color="1E293B")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    nodes = data.get("nodes", [])
    edges = data.get("edges", [])
    id_to_node = {n["id"]: n for n in nodes}

    edges_from = {}
    in_degree = {n["id"]: 0 for n in nodes}
    for e in edges:
        edges_from.setdefault(e["source"], []).append(e)
        if e["target"] in in_degree:
            in_degree[e["target"]] += 1

    # フローの実行順（上流からBFS、次に座標順）で並べ替え
    ordered_nodes = []
    visited = set()
    roots = sorted(
        [n for n in nodes if in_degree.get(n["id"], 0) == 0],
        key=lambda n: (0 if n["type"] == "terminal" else 1, n["y"], n["x"]),
    )
    queue = deque(n["id"] for n in roots)
    while queue:
        curr_id = queue.popleft()
        if curr_id in visited or curr_id not in id_to_node:
            continue
        visited.add(curr_id)
        ordered_nodes.append(id_to_node[curr_id])
        for e in edges_from.get(curr_id, []):
            if e["target"] not in visited:
                queue.append(e["target"])

    # 未訪問（ループ内や孤立ノード）も座標順で追加
    for n in sorted(nodes, key=lambda item: (item["y"], item["x"])):
        if n["id"] not in visited:
            ordered_nodes.append(n)

    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    for idx, n in enumerate(ordered_nodes, 1):
        row = idx + 1
        next_parts = []
        for e in edges_from.get(n["id"], []):
            tgt = id_to_node.get(e["target"])
            if not tgt:
                continue
            tgt_text = tgt["text"].replace("\n", " ")
            label = e.get("label", "").replace("\n", " ").strip()
            if label:
                next_parts.append(f"[{label}] {tgt_text}")
            else:
                next_parts.append(tgt_text)

        values = [
            idx,
            type_labels.get(n["type"], n["type"]),
            n["text"],
            "\n".join(next_parts),
            n["id"],
        ]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = body_font
            cell.border = border
            if idx % 2 == 0:
                cell.fill = alt_fill
            horiz = "center" if col in (1, 2) else "left"
            cell.alignment = Alignment(horizontal=horiz, vertical="center", wrap_text=True)

    # 列幅を内容に合わせて見やすく設定
    col_widths = {1: 8, 2: 20, 3: 36, 4: 38, 5: 38}
    for col_idx, width in col_widths.items():
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{max(1, len(ordered_nodes) + 1)}"
    wb.save(path)


def _parse_drawio_style(style_str: str) -> dict:
    result = {}
    if not style_str:
        return result
    for part in style_str.split(";"):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            k, v = part.split("=", 1)
            result[k.strip()] = v.strip()
        else:
            result[part] = True
    return result


def _clean_drawio_html(raw: str) -> str:
    if not raw:
        return ""
    text = raw
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(div|p)>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = html.unescape(text)
    return text.strip("\n")


def _extract_drawio_graph_roots(root: ET.Element):
    """
    Draw.io の非圧縮 XML と圧縮形式（<diagram> 内が base64 + raw deflate + URL エンコード）の
    両方から mxCell を含む XML ルート要素リストを抽出する。
    """
    if list(root.iter("mxCell")):
        return [root]

    roots = []
    for diag in root.iter("diagram"):
        raw = (diag.text or "").strip()
        if not raw:
            continue
        try:
            decoded_bytes = base64.b64decode(raw)
            inflated = zlib.decompress(decoded_bytes, -15)
            xml_text = urllib.parse.unquote(inflated.decode("utf-8"))
            sub_root = ET.fromstring(xml_text)
            if list(sub_root.iter("mxCell")):
                roots.append(sub_root)
        except Exception:
            continue
    return roots if roots else [root]


def import_drawio_data(path: str) -> dict:
    """Draw.io XML (.xml / .drawio 圧縮・非圧縮両対応) を読み込み、アプリ標準のシーン JSON 辞書に変換する"""
    tree = ET.parse(path)
    root = tree.getroot()
    graph_roots = _extract_drawio_graph_roots(root)

    nodes = []
    edges = []
    valid_ids = set()
    edge_cells = []

    # 1パス目: すべてのノード（vertex）を読み込み
    for g_root in graph_roots:
        for cell in g_root.iter("mxCell"):
            cid = cell.get("id")
            if not cid:
                continue
            if cell.get("vertex") == "1":
                geom = cell.find("mxGeometry")
                if geom is None:
                    continue
                x = float(geom.get("x", 0))
                y = float(geom.get("y", 0))
                w = max(40.0, float(geom.get("width", 100)))
                h = max(30.0, float(geom.get("height", 50)))
                style_str = cell.get("style", "")
                style = _parse_drawio_style(style_str)

                ntype = "process"
                if "rhombus" in style or style.get("shape") == "rhombus":
                    ntype = "decision"
                elif "ellipse" in style or style.get("shape") == "ellipse" or (style.get("rounded") == "1" and style.get("arcSize") == "50"):
                    ntype = "terminal"
                elif style.get("shape") == "parallelogram" or "parallelogram" in style_str:
                    ntype = "data"
                elif "text" in style or style.get("fillColor") == "none" and style.get("strokeColor") == "none":
                    ntype = "text"

                bg_color = style.get("fillColor")
                if bg_color in ("none", "default", True):
                    bg_color = None
                text_color = style.get("fontColor")
                if text_color in ("none", "default", True):
                    text_color = None
                line_color = style.get("strokeColor")
                if line_color in ("none", "default", True):
                    line_color = None

                try:
                    font_size = int(float(style.get("fontSize", 9)))
                except (TypeError, ValueError):
                    font_size = 9

                txt = _clean_drawio_html(cell.get("value", ""))
                # Draw.io の座標は左上基準のため、中心座標へ変換して完全な互換性を確保
                nodes.append({
                    "id": cid,
                    "type": ntype,
                    "x": x + w / 2.0,
                    "y": y + h / 2.0,
                    "w": w,
                    "h": h,
                    "text": txt,
                    "bg_color": bg_color,
                    "text_color": text_color,
                    "line_color": line_color,
                    "font": "ＭＳ ゴシック",
                    "font_size": font_size,
                })
                valid_ids.add(cid)
            elif cell.get("edge") == "1":
                edge_cells.append(cell)

    # 2パス目: すべてのエッジを読み込み（定義順に関係なく確実に接続）
    for cell in edge_cells:
        src = cell.get("source")
        tgt = cell.get("target")
        if src not in valid_ids or tgt not in valid_ids:
            continue
        style_str = cell.get("style", "")
        style = _parse_drawio_style(style_str)

        end_arrow = style.get("endArrow", "classic")
        start_arrow = style.get("startArrow", "none")
        has_end = end_arrow not in ("none", "0")
        has_start = start_arrow not in ("none", "0")
        if has_start and has_end:
            arrow = "both"
        elif has_start:
            arrow = "start"
        elif has_end:
            arrow = "end"
        else:
            arrow = "none"

        routing = "orthogonal" if "orthogonalEdgeStyle" in style_str else "straight"
        line_style = "dash" if style.get("dashed") == "1" else "solid"
        line_color = style.get("strokeColor")
        if line_color in ("none", "default", True):
            line_color = None

        try:
            width = max(1, min(5, int(float(style.get("strokeWidth", 2)))))
        except (TypeError, ValueError):
            width = 2

        edges.append({
            "source": src,
            "target": tgt,
            "label": _clean_drawio_html(cell.get("value", "")),
            "width": width,
            "style": line_style,
            "routing": routing,
            "arrow": arrow,
            "line_color": line_color,
            "font": "ＭＳ ゴシック",
            "font_size": 9,
            "waypoints": [],
            "text_offset": None,
        })

    return {"nodes": nodes, "edges": edges, "groups": []}


def export_drawio_file(data: dict, path: str):
    """現在のシーン JSON 辞書を Draw.io XML (.xml) としてエクスポートする"""
    mxfile = ET.Element("mxfile")
    diagram = ET.SubElement(mxfile, "diagram", id=str(uuid.uuid4()), name="ページ1")
    mx_graph_model = ET.SubElement(
        diagram,
        "mxGraphModel",
        dx="1000",
        dy="1000",
        grid="1",
        gridSize=str(GRID_SIZE),
        guides="1",
        tooltips="1",
        connect="1",
        arrows="1",
        fold="1",
        page="1",
        pageScale="1",
        pageWidth="827",
        pageHeight="1169",
        math="0",
        shadow="0",
    )
    root = ET.SubElement(mx_graph_model, "root")
    ET.SubElement(root, "mxCell", id="0")
    ET.SubElement(root, "mxCell", id="1", parent="0")

    for n in data.get("nodes", []):
        ntype = n.get("type", "process")
        if ntype == "decision":
            style = "rhombus;whiteSpace=wrap;html=1;"
        elif ntype == "terminal":
            style = "rounded=1;arcSize=50;whiteSpace=wrap;html=1;"
        elif ntype == "data":
            style = "shape=parallelogram;perimeter=parallelogramPerimeter;whiteSpace=wrap;html=1;fixedSize=1;"
        elif ntype == "text":
            style = "text;html=1;strokeColor=none;fillColor=none;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;"
        else:
            style = "rounded=1;arcSize=8;whiteSpace=wrap;html=1;"

        if ntype != "text":
            if n.get("bg_color"):
                style += f"fillColor={n['bg_color']};"
            if n.get("line_color"):
                style += f"strokeColor={n['line_color']};"
        if n.get("text_color"):
            style += f"fontColor={n['text_color']};"
        if n.get("font_size"):
            style += f"fontSize={int(n['font_size'])};"

        val = html.escape(n.get("text", "")).replace("\n", "<br>")
        cell = ET.SubElement(root, "mxCell", id=n["id"], value=val, style=style, vertex="1", parent="1")
        ET.SubElement(
            cell,
            "mxGeometry",
            x=str(n["x"] - n["w"] / 2.0),
            y=str(n["y"] - n["h"] / 2.0),
            width=str(n["w"]),
            height=str(n["h"]),
            **{"as": "geometry"},
        )

    for i, e in enumerate(data.get("edges", [])):
        style = (
            "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
            if e.get("routing") == "orthogonal"
            else "html=1;"
        )
        arr = e.get("arrow", "end")
        if arr == "none":
            style += "startArrow=none;endArrow=none;"
        elif arr == "end":
            style += "startArrow=none;endArrow=classic;"
        elif arr == "start":
            style += "startArrow=classic;endArrow=none;"
        elif arr == "both":
            style += "startArrow=classic;endArrow=classic;"

        if e.get("style") in ("dash", "dot"):
            style += "dashed=1;"
        if e.get("width"):
            style += f"strokeWidth={int(e['width'])};"
        if e.get("line_color"):
            style += f"strokeColor={e['line_color']};"

        val = html.escape(e.get("label", "")).replace("\n", "<br>")
        cell = ET.SubElement(
            root,
            "mxCell",
            id=f"edge_{i}",
            value=val,
            style=style,
            edge="1",
            parent="1",
            source=e["source"],
            target=e["target"],
        )
        ET.SubElement(cell, "mxGeometry", relative="1", **{"as": "geometry"})

    tree = ET.ElementTree(mxfile)
    if hasattr(ET, "indent"):
        ET.indent(tree, space="  ")
    tree.write(path, encoding="utf-8", xml_declaration=True)


def export_mermaid(data: dict, path: str):
    """安全な ID・テキストエスケープ付きで Mermaid Markdown を出力する"""
    lines = ["```mermaid", "graph TD"]

    def safe_id(raw_id: str) -> str:
        cleaned = re.sub(r"[^A-Za-z0-9_]", "", raw_id)
        return f"N_{cleaned}" if cleaned else "N_node"

    def escape_mermaid_text(raw: str) -> str:
        return raw.replace('"', "&quot;").replace("\n", "<br/>")

    for n in data.get("nodes", []):
        nid = safe_id(n["id"])
        text = escape_mermaid_text(n.get("text", ""))
        ntype = n.get("type", "process")
        if ntype == "decision":
            shape_open, shape_close = ("{", "}")
        elif ntype == "terminal":
            shape_open, shape_close = ("([", "])")
        elif ntype == "data":
            shape_open, shape_close = ("[/", "/]")
        else:
            shape_open, shape_close = ("[", "]")
        lines.append(f'    {nid}{shape_open}"{text}"{shape_close}')

    for e in data.get("edges", []):
        src = safe_id(e["source"])
        tgt = safe_id(e["target"])
        label = escape_mermaid_text(e.get("label", ""))
        arr_type = e.get("arrow", "end")
        is_dotted = e.get("style", "solid") in ("dash", "dot")

        if arr_type == "both":
            arrow = "<-.->" if is_dotted else "<-->"
        elif arr_type == "start":
            arrow = "<-.-" if is_dotted else "<--"
        elif arr_type == "end":
            arrow = "-.->" if is_dotted else "-->"
        else:
            arrow = "-.-" if is_dotted else "---"

        if label:
            lines.append(f'    {src} {arrow}|"{label}"| {tgt}')
        else:
            lines.append(f"    {src} {arrow} {tgt}")

    lines.append("```")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def _build_arrow_triangle_points(p_from, p_tip, line_width: int):
    dx = p_tip.x() - p_from.x()
    dy = p_tip.y() - p_from.y()
    if abs(dx) < 1e-4 and abs(dy) < 1e-4:
        return None
    angle = math.atan2(dy, dx)
    arrow_size = 11.0 + line_width * 1.4
    ap1 = p_tip - QPointF(math.cos(angle + math.pi / 6.5) * arrow_size, math.sin(angle + math.pi / 6.5) * arrow_size)
    ap2 = p_tip - QPointF(math.cos(angle - math.pi / 6.5) * arrow_size, math.sin(angle - math.pi / 6.5) * arrow_size)
    return (p_tip, ap1, ap2)


def _qcolor_to_dxf_true_color(qcolor) -> int:
    return (qcolor.red() << 16) | (qcolor.green() << 8) | qcolor.blue()


def export_dxf(scene, path: str, dxf_version: str = "R2010"):
    """直角配線・テキストノード・両端矢印・線種・色・レイヤーに完全対応した DXF ファイルを出力する"""
    import ezdxf  # 遅延インポート

    doc = ezdxf.new(dxf_version, setup=True)
    msp = doc.modelspace()

    # レイヤーを分離して CAD 側で編集しやすくする
    for layer_name in ("SHAPES", "EDGES", "TEXT"):
        if layer_name not in doc.layers:
            doc.layers.add(layer_name)

    # 破線・点線の線種定義を確保
    if "DASHED" not in doc.linetypes:
        doc.linetypes.add("DASHED", pattern=[12.0, 8.0, -4.0])
    if "DOTTED" not in doc.linetypes:
        doc.linetypes.add("DOTTED", pattern=[4.0, 1.0, -3.0])

    linetype_map = {
        "solid": "CONTINUOUS",
        "dash": "DASHED",
        "dot": "DOTTED",
    }

    for item in scene.items():
        if scene.is_transient_item(item):
            continue

        if isinstance(item, NodeItem):
            x, y = item.scenePos().x(), -item.scenePos().y()
            t = item.node_type
            # テキストノードは枠線を描かない
            if t != "text":
                local_pts = item.get_local_polygon_points()
                coords = [(x + p.x(), y - p.y()) for p in local_pts]
                if coords:
                    node_attrs = {"layer": "SHAPES"}
                    pen_color = item.default_pen.color() if hasattr(item, "default_pen") else None
                    if pen_color and pen_color.isValid():
                        node_attrs["true_color"] = _qcolor_to_dxf_true_color(pen_color)
                    msp.add_lwpolyline(coords, close=True, dxfattribs=node_attrs)

            if item.raw_text:
                text_h = max(8.0, float(item.font_size) * 1.3)
                line_step = text_h * 1.35
                ls = item.raw_text.split("\n")
                sy = y + (len(ls) - 1) * (line_step / 2.0)
                txt_attrs = {"height": text_h, "layer": "TEXT"}
                if item.text_color and item.text_color.isValid():
                    txt_attrs["true_color"] = _qcolor_to_dxf_true_color(item.text_color)
                for i, l in enumerate(ls):
                    msp.add_text(l, dxfattribs=txt_attrs).set_placement(
                        (x, sy - i * line_step),
                        align=ezdxf.enums.TextEntityAlignment.MIDDLE_CENTER,
                    )

        elif isinstance(item, EdgeItem):
            edge_attrs = {
                "layer": "EDGES",
                "linetype": linetype_map.get(item.line_style, "CONTINUOUS"),
            }
            edge_color = item.default_pen.color() if hasattr(item, "default_pen") else None
            if edge_color and edge_color.isValid():
                edge_attrs["true_color"] = _qcolor_to_dxf_true_color(edge_color)

            pts = item.get_polyline_points(clipped=True)
            for i in range(len(pts) - 1):
                msp.add_line((pts[i].x(), -pts[i].y()), (pts[i + 1].x(), -pts[i + 1].y()), dxfattribs=edge_attrs)

            if item.raw_text:
                base = item.get_auto_text_pos()
                if base is not None:
                    pos = base + (item.text_item.manual_offset if item.text_item.manual_offset else QPointF(0, 0))
                    mx = pos.x() + item.text_item.boundingRect().width() / 2.0
                    my = -(pos.y() + item.text_item.boundingRect().height() / 2.0)
                    text_h = max(8.0, float(item.font_size) * 1.15)
                    line_step = text_h * 1.3
                    ls = item.raw_text.split("\n")
                    sy = my + (len(ls) - 1) * (line_step / 2.0)
                    for i, l in enumerate(ls):
                        msp.add_text(l, dxfattribs={"height": text_h, "layer": "TEXT"}).set_placement(
                            (mx, sy - i * line_step),
                            align=ezdxf.enums.TextEntityAlignment.MIDDLE_CENTER,
                        )

            arrow_attrs = {"layer": "EDGES"}
            if "true_color" in edge_attrs:
                arrow_attrs["true_color"] = edge_attrs["true_color"]

            if item.arrow in ("end", "both") and hasattr(item, "arrow_p1") and hasattr(item, "arrow_p2"):
                tri = _build_arrow_triangle_points(item.arrow_p1, item.arrow_p2, item.line_width)
                if tri:
                    msp.add_lwpolyline([(p.x(), -p.y()) for p in tri], close=True, dxfattribs=arrow_attrs)

            if item.arrow in ("start", "both") and hasattr(item, "start_arrow_p1") and hasattr(item, "start_arrow_p2"):
                tri = _build_arrow_triangle_points(item.start_arrow_p1, item.start_arrow_p2, item.line_width)
                if tri:
                    msp.add_lwpolyline([(p.x(), -p.y()) for p in tri], close=True, dxfattribs=arrow_attrs)

    doc.saveas(path)


def _sanitize_jwcad_text(line: str) -> str:
    """Jw_cad クリップボード形式の ch コマンドで構文崩れを起こす文字を安全に整形する"""
    return line.replace("\r", "").replace('"', "”")


def build_jwcad_text(scene) -> str:
    """直角配線・テキストノード・全矢印種別に完全対応した Jw_cad クリップボード文字列を生成する"""
    td = ["JwcTemp", "hq", "lc7", "lt1"]

    def add_polygon(ps):
        for i in range(len(ps)):
            p1 = ps[i]
            p2 = ps[(i + 1) % len(ps)]
            td.append(f"{p1[0]} {p1[1]} {p2[0]} {p2[1]}")

    for item in scene.items():
        if scene.is_transient_item(item):
            continue

        if isinstance(item, NodeItem):
            x, y = item.scenePos().x(), -item.scenePos().y()
            if item.node_type != "text":
                local_pts = item.get_local_polygon_points()
                coords = [(x + p.x(), y - p.y()) for p in local_pts]
                if coords:
                    add_polygon(coords)

            if item.raw_text:
                ls = item.raw_text.split("\n")
                sy = y + (len(ls) - 1) * 7.5
                for i, l in enumerate(ls):
                    safe_l = _sanitize_jwcad_text(l)
                    wc = sum(2 if unicodedata.east_asian_width(c) in "FWA" else 1 for c in safe_l)
                    td.append(f'ch {x - wc * 2.5} {sy - i * 15 - 6.0} 10 0 "{safe_l}')

        elif isinstance(item, EdgeItem):
            pts = item.get_polyline_points(clipped=True)
            for i in range(len(pts) - 1):
                td.append(f"{pts[i].x()} {-pts[i].y()} {pts[i + 1].x()} {-pts[i + 1].y()}")

            if item.raw_text:
                base = item.get_auto_text_pos()
                if base is not None:
                    pos = base + (item.text_item.manual_offset if item.text_item.manual_offset else QPointF(0, 0))
                    mx = pos.x() + item.text_item.boundingRect().width() / 2.0
                    my = -(pos.y() + item.text_item.boundingRect().height() / 2.0)
                    ls = item.raw_text.split("\n")
                    sy = my + (len(ls) - 1) * 6.0
                    for i, l in enumerate(ls):
                        safe_l = _sanitize_jwcad_text(l)
                        wc = sum(2 if unicodedata.east_asian_width(c) in "FWA" else 1 for c in safe_l)
                        td.append(f'ch {mx - wc * 2.5} {sy - i * 12 - 5.0} 10 0 "{safe_l}')

            if item.arrow in ("end", "both") and hasattr(item, "arrow_p1") and hasattr(item, "arrow_p2"):
                tri = _build_arrow_triangle_points(item.arrow_p1, item.arrow_p2, item.line_width)
                if tri:
                    add_polygon([(p.x(), -p.y()) for p in tri])

            if item.arrow in ("start", "both") and hasattr(item, "start_arrow_p1") and hasattr(item, "start_arrow_p2"):
                tri = _build_arrow_triangle_points(item.start_arrow_p1, item.start_arrow_p2, item.line_width)
                if tri:
                    add_polygon([(p.x(), -p.y()) for p in tri])

    return "\r\n".join(td) + "\r\n"


def export_scene_visual(scene, path: str, data: dict, dxf_version: str = "R2010") -> bool:
    """
    PNG / JPEG / SVG / PDF / DXF / Mermaid へのエクスポートを安全に実行する。
    一時アイテムを先に非表示にしてから範囲を計測し、例外時も必ず表示状態を復元する。
    """
    lower_path = path.lower()
    scene.clearSelection()
    hidden = scene.hide_transient_items()
    old_grid = scene.draw_grid
    scene.draw_grid = False

    try:
        rect = scene.get_content_bounding_rect()
        if rect.isEmpty():
            return False

        padded = rect.adjusted(-24, -24, 24, 24)

        if lower_path.endswith((".png", ".jpg", ".jpeg")):
            # 2倍解像度レンダリングで文字・斜め線をくっきり美しく出力
            scale = 2.0
            img_w = max(1, int(math.ceil(padded.width() * scale)))
            img_h = max(1, int(math.ceil(padded.height() * scale)))
            img = QImage(img_w, img_h, QImage.Format.Format_ARGB32)
            img.fill(Qt.GlobalColor.white)
            painter = QPainter(img)
            if not painter.isActive():
                raise IOError("画像描画コンテキストの初期化に失敗しました。")
            try:
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
                scene.render(painter, QRectF(0, 0, img_w, img_h), padded)
            finally:
                painter.end()
            if not img.save(path):
                raise IOError("画像ファイルの保存に失敗しました。")

        elif lower_path.endswith(".svg"):
            gen = QSvgGenerator()
            gen.setFileName(path)
            gen.setSize(padded.size().toSize())
            gen.setViewBox(QRectF(0, 0, padded.width(), padded.height()))
            painter = QPainter(gen)
            if not painter.isActive():
                raise IOError("SVGファイルへの書き込みを開始できませんでした。別のアプリで開いていないか確認してください。")
            try:
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                scene.render(painter, QRectF(0, 0, padded.width(), padded.height()), padded)
            finally:
                painter.end()

        elif lower_path.endswith(".pdf"):
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            printer.setOutputFileName(path)
            layout = QPageLayout(
                QPageSize(padded.size(), QPageSize.Unit.Point),
                QPageLayout.Orientation.Portrait,
                QMarginsF(0, 0, 0, 0),
            )
            printer.setPageLayout(layout)
            painter = QPainter(printer)
            if not painter.isActive():
                raise IOError("PDFファイルへの書き込みを開始できませんでした。別のアプリで開いていないか確認してください。")
            try:
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                scene.render(painter, QRectF(printer.pageRect(QPrinter.Unit.DevicePixel)), padded)
            finally:
                painter.end()

        elif lower_path.endswith(".dxf"):
            export_dxf(scene, path, dxf_version=dxf_version)

        elif lower_path.endswith(".md"):
            export_mermaid(data, path)

        else:
            raise ValueError(f"未対応のファイル形式です: {path}")

        return True
    finally:
        scene.draw_grid = old_grid
        for item in hidden:
            try:
                if item.scene() == scene:
                    item.show()
            except RuntimeError:
                pass
