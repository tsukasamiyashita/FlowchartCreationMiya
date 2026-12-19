import math
from typing import Any, Dict, List, Optional, Sequence, Tuple

Point2D = Tuple[float, float]

DECISION_SIDES = ("top", "right", "bottom", "left")
DECISION_SIDE_ANGLES = {
    "top": -math.pi / 2.0,
    "right": 0.0,
    "bottom": math.pi / 2.0,
    "left": math.pi,
}


def angle_diff(a: float, b: float) -> float:
    """2つの角度（ラジアン）の最小絶対差 [0, pi] を返す"""
    diff = abs(a - b) % (2.0 * math.pi)
    return 2.0 * math.pi - diff if diff > math.pi else diff


def get_decision_side_order(dx: float, dy: float) -> List[str]:
    """方向ベクトル (dx, dy) に対するひし形の4つの角の優先順位リストを返す"""
    if abs(dx) < 1e-4 and abs(dy) < 1e-4:
        return ["bottom", "right", "left", "top"]
    ang = math.atan2(dy, dx)
    return sorted(DECISION_SIDES, key=lambda s: angle_diff(ang, DECISION_SIDE_ANGLES[s]))


def get_diamond_anchors(cx: float, cy: float, w: float, h: float) -> Dict[str, Point2D]:
    """ひし形（decision）の4つの角（上・右・下・左）の座標を返す"""
    dw = w / 2.0 + 10.0
    dh = h / 2.0 + 10.0
    return {
        "top": (cx, cy - dh),
        "right": (cx + dw, cy),
        "bottom": (cx, cy + dh),
        "left": (cx - dw, cy),
    }


def assign_decision_outgoing_sides(
    cx: float,
    cy: float,
    w: float,
    outgoing_targets: Sequence[Tuple[Any, float, float]],
) -> Dict[Any, str]:
    """
    ひし形ノードから出るすべての接続線に対し、一般的なフローチャートのルールに沿って
    重複しにくいように4つの角（top / right / bottom / left）を割り当てる。

    outgoing_targets: [(edge_key, target_x, target_y), ...]
    """
    if not outgoing_targets:
        return {}

    dw = w / 2.0 + 10.0
    info: Dict[Any, Tuple[float, float, float, List[str]]] = {}
    keys: List[Any] = []
    for key, tx, ty in outgoing_targets:
        dx = tx - cx
        dy = ty - cy
        ang = math.atan2(dy, dx) if (abs(dx) >= 1e-4 or abs(dy) >= 1e-4) else math.pi / 2.0
        order = get_decision_side_order(dx, dy)
        info[key] = (dx, dy, ang, order)
        keys.append(key)

    if len(keys) == 1:
        k = keys[0]
        return {k: info[k][3][0]}

    # 複数エッジで同じ垂直角（bottom / top）が競合し、
    # 左右に分かれており十分横方向にも離れている場合は左右対称に left / right を優先する
    preferred_override: Dict[Any, List[str]] = {}
    horiz_threshold = max(40.0, dw * 0.5)
    for v_side in ("bottom", "top"):
        contenders = [k for k in keys if info[k][3][0] == v_side]
        if len(contenders) >= 2:
            centered = [k for k in contenders if abs(info[k][0]) < horiz_threshold]
            lefts = [k for k in contenders if info[k][0] <= -horiz_threshold]
            rights = [k for k in contenders if info[k][0] >= horiz_threshold]
            if not centered and lefts and rights:
                opp_v = "top" if v_side == "bottom" else "bottom"
                for k in lefts:
                    preferred_override[k] = ["left", v_side, "right", opp_v]
                for k in rights:
                    preferred_override[k] = ["right", v_side, "left", opp_v]

    def sort_key(k: Any):
        _, _, ang, order = info[k]
        first = preferred_override[k][0] if k in preferred_override else order[0]
        return (angle_diff(ang, DECISION_SIDE_ANGLES[first]), id(k))

    ordered_keys = sorted(keys, key=sort_key)
    used_sides = set()
    assigned: Dict[Any, str] = {}

    for k in ordered_keys:
        _, _, _, order = info[k]
        candidates = preferred_override.get(k, order)
        chosen = None
        for s in candidates:
            if s not in used_sides:
                chosen = s
                break
        if chosen is None:
            chosen = candidates[0]
        assigned[k] = chosen
        used_sides.add(chosen)

    return assigned


def compute_parallel_offset(pair_index: int, pair_count: int, spacing: float = 18.0) -> float:
    """同一ノードペア間の多重・双方向接続を分離するための平行オフセット量を返す"""
    if pair_count <= 1:
        return 0.0
    center = (pair_count - 1) / 2.0
    return (pair_index - center) * spacing


def _dedup_points(pts: Sequence[Point2D]) -> List[Point2D]:
    if not pts:
        return []
    dedup = [pts[0]]
    for pt in pts[1:]:
        if abs(pt[0] - dedup[-1][0]) + abs(pt[1] - dedup[-1][1]) > 1e-3:
            dedup.append(pt)
    return dedup


def build_edge_polyline(
    raw_pts: Sequence[Point2D],
    routing: str,
    src_side: Optional[str],
    tgt_side: Optional[str],
    min_v_clearance: float,
    parallel_offset: float = 0.0,
) -> List[Point2D]:
    """
    始点・ウェイポイント・終点から、直線または直角配線のポリライン頂点列を生成する。
    ひし形の4つの角からの出発・到着時の逆方向貫通回避、および多重接続の平行分離に対応する。
    """
    if len(raw_pts) < 2:
        return list(raw_pts)

    # 直線配線
    if routing != "orthogonal":
        pts = list(raw_pts)
        # ウェイポイントがなく、同一ノードペアに複数エッジ（双方向など）がある場合は法線方向へ分離
        if len(pts) == 2 and abs(parallel_offset) > 1e-3:
            x1, y1 = pts[0]
            x2, y2 = pts[1]
            dx, dy = x2 - x1, y2 - y1
            length = math.hypot(dx, dy)
            if length > 1e-3:
                nx, ny = -dy / length, dx / length
                # 端点自体は角または外周に留めるため、中間に2点の軽い屈折オフセットを入れて分離
                if src_side is not None or tgt_side is not None:
                    m1x = x1 + dx * 0.25 + nx * parallel_offset
                    m1y = y1 + dy * 0.25 + ny * parallel_offset
                    m2x = x1 + dx * 0.75 + nx * parallel_offset
                    m2y = y1 + dy * 0.75 + ny * parallel_offset
                    pts = [(x1, y1), (m1x, m1y), (m2x, m2y), (x2, y2)]
                else:
                    pts = [
                        (x1 + nx * parallel_offset, y1 + ny * parallel_offset),
                        (x2 + nx * parallel_offset, y2 + ny * parallel_offset),
                    ]
        return _dedup_points(pts)

    # 直角配線
    expanded: List[Point2D] = [raw_pts[0]]
    stub_len = 24.0

    for i in range(1, len(raw_pts)):
        p1x, p1y = raw_pts[i - 1]
        p2x, p2y = raw_pts[i]
        dx_signed = p2x - p1x
        dy_signed = p2y - p1y
        dx = abs(dx_signed)
        dy = abs(dy_signed)
        is_first_seg = (i == 1)
        is_last_seg = (i == len(raw_pts) - 1)
        off = parallel_offset if (len(raw_pts) == 2) else 0.0

        # 同軸（真縦・真横）かつ多重接続オフセットがある場合
        if (dx <= 1e-3 or dy <= 1e-3) and abs(off) > 1e-3:
            if dx <= 1e-3 and dy > 1e-3:
                # 縦一直線 → 横にオフセットして迂回
                ox = p1x + off
                m1y = p1y + dy_signed * 0.22
                m2y = p1y + dy_signed * 0.78
                if src_side is None and tgt_side is None:
                    expanded[-1] = (ox, p1y)
                    expanded.append((ox, p2y))
                else:
                    expanded.append((p1x, m1y))
                    expanded.append((ox, m1y))
                    expanded.append((ox, m2y))
                    expanded.append((p2x, m2y))
                    expanded.append((p2x, p2y))
                continue
            elif dy <= 1e-3 and dx > 1e-3:
                # 横一直線 → 縦にオフセットして迂回
                oy = p1y + off
                m1x = p1x + dx_signed * 0.22
                m2x = p1x + dx_signed * 0.78
                if src_side is None and tgt_side is None:
                    expanded[-1] = (p1x, oy)
                    expanded.append((p2x, oy))
                else:
                    expanded.append((m1x, p1y))
                    expanded.append((m1x, oy))
                    expanded.append((m2x, oy))
                    expanded.append((m2x, p2y))
                    expanded.append((p2x, p2y))
                continue

        if dx > 1e-3 and dy > 1e-3:
            # 1) ひし形の左右角から出発
            if is_first_seg and src_side in ("left", "right"):
                moving_outward = (
                    (src_side == "right" and dx_signed > 1.0)
                    or (src_side == "left" and dx_signed < -1.0)
                )
                if moving_outward:
                    if is_last_seg and ((dy < min_v_clearance and dx > dy) or tgt_side in ("left", "right")):
                        mid_x = (p1x + p2x) / 2.0 + off
                        expanded.append((mid_x, p1y))
                        expanded.append((mid_x, p2y))
                    else:
                        # L字型: 左右の角から水平に進み、終点の上/下へ垂直に折れる
                        corner_x = p2x + off
                        if abs(off) > 1e-3 and tgt_side is not None:
                            mid_y = (p1y + p2y) / 2.0
                            expanded.append((corner_x, p1y))
                            expanded.append((corner_x, mid_y))
                            expanded.append((p2x, mid_y))
                        else:
                            expanded.append((p2x, p1y))
                else:
                    stub = stub_len if src_side == "right" else -stub_len
                    out_x = p1x + stub + off
                    mid_y = (p1y + p2y) / 2.0
                    expanded.append((out_x, p1y))
                    expanded.append((out_x, mid_y))
                    expanded.append((p2x, mid_y))

            # 2) ひし形の上下角から出発
            elif is_first_seg and src_side in ("top", "bottom"):
                moving_outward = (
                    (src_side == "bottom" and dy_signed > 1.0)
                    or (src_side == "top" and dy_signed < -1.0)
                )
                if moving_outward:
                    mid_y = (p1y + p2y) / 2.0 + off
                    expanded.append((p1x, mid_y))
                    expanded.append((p2x, mid_y))
                else:
                    # 上下角から逆方向へ向かう場合、ひし形を貫通しないよう外側へ逃がしてから迂回
                    stub = stub_len if src_side == "bottom" else -stub_len
                    out_y = p1y + stub
                    mid_x = (p1x + p2x) / 2.0 + off
                    expanded.append((p1x, out_y))
                    expanded.append((mid_x, out_y))
                    expanded.append((mid_x, p2y))

            # 3) ひし形の左右角へ到着
            elif is_last_seg and tgt_side in ("left", "right"):
                approaching_correctly = (
                    (tgt_side == "left" and dx_signed > 1.0)
                    or (tgt_side == "right" and dx_signed < -1.0)
                )
                if approaching_correctly:
                    if len(raw_pts) == 2 and dy < min_v_clearance and dx > dy:
                        mid_x = (p1x + p2x) / 2.0 + off
                        expanded.append((mid_x, p1y))
                        expanded.append((mid_x, p2y))
                    else:
                        expanded.append((p1x, p2y))
                else:
                    stub = -stub_len if tgt_side == "left" else stub_len
                    in_x = p2x + stub + off
                    mid_y = (p1y + p2y) / 2.0
                    expanded.append((p1x, mid_y))
                    expanded.append((in_x, mid_y))
                    expanded.append((in_x, p2y))

            # 4) ひし形の上下角へ到着
            elif is_last_seg and tgt_side in ("top", "bottom"):
                approaching_correctly = (
                    (tgt_side == "top" and dy_signed > 1.0)
                    or (tgt_side == "bottom" and dy_signed < -1.0)
                )
                if approaching_correctly:
                    mid_y = (p1y + p2y) / 2.0 + off
                    expanded.append((p1x, mid_y))
                    expanded.append((p2x, mid_y))
                else:
                    stub = -stub_len if tgt_side == "top" else stub_len
                    in_y = p2y + stub
                    mid_x = (p1x + p2x) / 2.0 + off
                    expanded.append((mid_x, p1y))
                    expanded.append((mid_x, in_y))
                    expanded.append((p2x, in_y))

            # 5) 一般ノード同士
            else:
                use_horizontal_first = (
                    len(raw_pts) == 2 and dy < min_v_clearance and dx > dy
                )
                if use_horizontal_first:
                    mid_x = (p1x + p2x) / 2.0 + off
                    expanded.append((mid_x, p1y))
                    expanded.append((mid_x, p2y))
                else:
                    mid_y = (p1y + p2y) / 2.0 + off
                    expanded.append((p1x, mid_y))
                    expanded.append((p2x, mid_y))

        expanded.append((p2x, p2y))

    return _dedup_points(expanded)


def compute_polyline_label_pos(
    pts: Sequence[Point2D],
    label_w: float,
    label_h: float,
    src_is_decision: bool = False,
) -> Point2D:
    """
    ポリライン上の見やすいラベル配置位置（左上座標）を高速に算出する。
    分岐（ひし形）から出る線の場合は、ひし形の角の近く（第1セグメント付近）に配置して
    「はい／いいえ」などの条件を読み取りやすくする。
    """
    if len(pts) < 2:
        if pts:
            return (pts[0][0] - label_w / 2.0, pts[0][1] - label_h / 2.0 - 14.0)
        return (0.0, 0.0)

    # 分岐ノード発の場合、第1セグメントの角付近に配置
    if src_is_decision:
        x0, y0 = pts[0]
        x1, y1 = pts[1]
        seg_dx = x1 - x0
        seg_dy = y1 - y0
        seg_len = math.hypot(seg_dx, seg_dy)
        if seg_len > 1e-3:
            # 角から程よく離れた位置（長すぎるL字線でも角の近くに留める）
            dist = min(seg_len * 0.5, max(28.0, label_w * 0.5 + 12.0))
            if seg_len < dist + 8.0:
                dist = seg_len * 0.5
            t = dist / seg_len
            ax = x0 + seg_dx * t
            ay = y0 + seg_dy * t
            if abs(seg_dx) >= abs(seg_dy):
                # 水平セグメント: 線の少し上へ
                return (ax - label_w / 2.0, ay - label_h - 6.0)
            else:
                # 垂直セグメント: 線の右側へオフセット（線との重なりを回避）
                return (ax + 8.0, ay - label_h / 2.0)

    # 一般エッジ: ポリライン総延長のちょうど中点を線形補間で高速算出
    seg_lengths = []
    total_len = 0.0
    for i in range(len(pts) - 1):
        d = math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1])
        seg_lengths.append(d)
        total_len += d

    if total_len <= 1e-3:
        return (pts[0][0] - label_w / 2.0, pts[0][1] - label_h / 2.0 - 14.0)

    half = total_len * 0.5
    acc = 0.0
    cx, cy = pts[0]
    seg_dx, seg_dy = 1.0, 0.0
    for i, d in enumerate(seg_lengths):
        if acc + d >= half and d > 1e-3:
            t = (half - acc) / d
            cx = pts[i][0] + (pts[i + 1][0] - pts[i][0]) * t
            cy = pts[i][1] + (pts[i + 1][1] - pts[i][1]) * t
            seg_dx = pts[i + 1][0] - pts[i][0]
            seg_dy = pts[i + 1][1] - pts[i][1]
            break
        acc += d

    if abs(seg_dx) >= abs(seg_dy):
        return (cx - label_w / 2.0, cy - label_h - 6.0)
    return (cx + 8.0, cy - label_h / 2.0)
