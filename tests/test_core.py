import base64
import os
import tempfile
import unittest
import urllib.parse
import xml.etree.ElementTree as ET
import zlib

import exporters
import routing


class TestDecisionRouting(unittest.TestCase):
    def test_diamond_anchors(self):
        anchors = routing.get_diamond_anchors(100.0, 200.0, 100.0, 60.0)
        self.assertEqual(anchors["top"], (100.0, 160.0))
        self.assertEqual(anchors["right"], (160.0, 200.0))
        self.assertEqual(anchors["bottom"], (100.0, 240.0))
        self.assertEqual(anchors["left"], (40.0, 200.0))

    def test_outgoing_side_assignments(self):
        cases = [
            ("下+右下", [("はい", 0, 160), ("いいえ", 180, 160)], {"はい": "bottom", "いいえ": "right"}),
            ("下+左下", [("はい", 0, 160), ("いいえ", -180, 160)], {"はい": "bottom", "いいえ": "left"}),
            ("左下+右下(対称)", [("左", -140, 160), ("右", 140, 160)], {"左": "left", "右": "right"}),
            ("3分岐", [("左", -160, 160), ("下", 0, 160), ("右", 160, 160)], {"左": "left", "下": "bottom", "右": "right"}),
            ("右+下", [("右", 180, 0), ("下", 0, 160)], {"右": "right", "下": "bottom"}),
            ("左+右", [("左", -180, 0), ("右", 180, 0)], {"左": "left", "右": "right"}),
            ("単一(斜め)", [("次", 100, 160)], {"次": "bottom"}),
            ("下+左上", [("はい", 0, 160), ("戻る", -160, -140)], {"はい": "bottom", "戻る": "left"}),
            ("上+下", [("上", 0, -160), ("下", 0, 160)], {"上": "top", "下": "bottom"}),
            ("4分岐", [("上", 0, -160), ("右", 180, 0), ("下", 0, 160), ("左", -180, 0)],
             {"上": "top", "右": "right", "下": "bottom", "左": "left"}),
        ]
        for name, targets, expected in cases:
            with self.subTest(name=name):
                res = routing.assign_decision_outgoing_sides(0.0, 0.0, 100.0, targets)
                self.assertEqual(res, expected)

    def test_orthogonal_right_corner_l_shape(self):
        pts = routing.build_edge_polyline(
            [(60.0, 0.0), (180.0, 160.0)],
            routing="orthogonal",
            src_side="right",
            tgt_side=None,
            min_v_clearance=66.0,
        )
        # 右角から水平にターゲットXまで進んでから垂直に折れる
        self.assertEqual(pts, [(60.0, 0.0), (180.0, 0.0), (180.0, 160.0)])

    def test_orthogonal_reverse_stub_avoids_diamond_penetration(self):
        # 下角 (0, 40) から上方向 (120, -100) へ行く場合は下方向へ一旦逃がす
        pts = routing.build_edge_polyline(
            [(0.0, 40.0), (120.0, -100.0)],
            routing="orthogonal",
            src_side="bottom",
            tgt_side=None,
            min_v_clearance=66.0,
        )
        self.assertGreater(pts[1][1], pts[0][1], "下角から一度外側（下）へ抜けること")

        # 到着側が左角 (-60, 0) なのに右側 (100, -120) から入る場合も左へ迂回する
        pts_in = routing.build_edge_polyline(
            [(100.0, -120.0), (-60.0, 0.0)],
            routing="orthogonal",
            src_side=None,
            tgt_side="left",
            min_v_clearance=66.0,
        )
        self.assertLess(pts_in[-2][0], pts_in[-1][0], "左角の手前からアプローチすること")

    def test_parallel_offset_separates_bidirectional_edges(self):
        off_a = routing.compute_parallel_offset(0, 2, spacing=18.0)
        off_b = routing.compute_parallel_offset(1, 2, spacing=18.0)
        self.assertAlmostEqual(off_a, -9.0)
        self.assertAlmostEqual(off_b, 9.0)

        pts_a = routing.build_edge_polyline(
            [(0.0, 0.0), (0.0, 200.0)],
            routing="orthogonal",
            src_side=None,
            tgt_side=None,
            min_v_clearance=66.0,
            parallel_offset=off_a,
        )
        pts_b = routing.build_edge_polyline(
            [(0.0, 200.0), (0.0, 0.0)],
            routing="orthogonal",
            src_side=None,
            tgt_side=None,
            min_v_clearance=66.0,
            parallel_offset=off_b,
        )
        self.assertNotEqual(pts_a[0][0], pts_b[0][0])

        # 直線配線でも符号反転で重ならないこと
        st_a = routing.build_edge_polyline(
            [(0.0, 0.0), (200.0, 0.0)],
            routing="straight",
            src_side=None,
            tgt_side=None,
            min_v_clearance=66.0,
            parallel_offset=off_a,
        )
        st_b = routing.build_edge_polyline(
            [(200.0, 0.0), (0.0, 0.0)],
            routing="straight",
            src_side=None,
            tgt_side=None,
            min_v_clearance=66.0,
            parallel_offset=-off_b,
        )
        self.assertNotAlmostEqual(st_a[0][1], st_b[0][1])

    def test_decision_label_placed_near_corner(self):
        pts = [(60.0, 0.0), (260.0, 0.0), (260.0, 180.0)]
        lx, ly = routing.compute_polyline_label_pos(pts, label_w=36.0, label_h=20.0, src_is_decision=True)
        # L字線の中央(260付近)ではなくひし形右角(60, 0)の近くかつ線の少し上に配置される
        self.assertLess(lx, 120.0)
        self.assertLess(ly, 0.0)


class TestExportersCore(unittest.TestCase):
    def test_drawio_uncompressed_roundtrip(self):
        sample = {
            "nodes": [
                {"id": "n1", "type": "terminal", "x": 100.0, "y": 50.0, "w": 100.0, "h": 50.0, "text": "開始"},
                {"id": "n2", "type": "decision", "x": 100.0, "y": 200.0, "w": 120.0, "h": 60.0, "text": "OK?"},
                {"id": "n3", "type": "process", "x": 100.0, "y": 350.0, "w": 100.0, "h": 50.0, "text": "実行"},
            ],
            "edges": [
                {"source": "n1", "target": "n2", "label": "", "routing": "orthogonal", "arrow": "end", "style": "solid", "width": 2},
                {"source": "n2", "target": "n3", "label": "はい", "routing": "orthogonal", "arrow": "end", "style": "dash", "width": 2},
            ],
            "groups": [],
        }
        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "sample.xml")
            exporters.export_drawio_file(sample, path)
            loaded = exporters.import_drawio_data(path)
            self.assertEqual(len(loaded["nodes"]), 3)
            self.assertEqual(len(loaded["edges"]), 2)
            types = {n["id"]: n["type"] for n in loaded["nodes"]}
            self.assertEqual(types["n1"], "terminal")
            self.assertEqual(types["n2"], "decision")
            self.assertEqual(types["n3"], "process")
            self.assertEqual(loaded["edges"][1]["label"], "はい")
            self.assertEqual(loaded["edges"][1]["style"], "dash")

    def test_drawio_compressed_import(self):
        inner_xml = (
            '<mxGraphModel><root>'
            '<mxCell id="0"/><mxCell id="1" parent="0"/>'
            '<mxCell id="v1" value="条件分岐" style="rhombus;whiteSpace=wrap;html=1;" vertex="1" parent="1">'
            '<mxGeometry x="100" y="100" width="120" height="80" as="geometry"/></mxCell>'
            '<mxCell id="v2" value="次の処理" style="rounded=1;whiteSpace=wrap;html=1;" vertex="1" parent="1">'
            '<mxGeometry x="100" y="260" width="120" height="60" as="geometry"/></mxCell>'
            '<mxCell id="e1" value="はい" style="edgeStyle=orthogonalEdgeStyle;endArrow=classic;" edge="1" parent="1" source="v1" target="v2">'
            '<mxGeometry relative="1" as="geometry"/></mxCell>'
            '</root></mxGraphModel>'
        )
        encoded_uri = urllib.parse.quote(inner_xml, safe="").encode("utf-8")
        compressor = zlib.compressobj(9, zlib.DEFLATED, -15)
        deflated = compressor.compress(encoded_uri) + compressor.flush()
        b64 = base64.b64encode(deflated).decode("ascii")

        mxfile = ET.Element("mxfile")
        diag = ET.SubElement(mxfile, "diagram", id="d1", name="Page-1")
        diag.text = b64

        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "compressed.drawio")
            ET.ElementTree(mxfile).write(path, encoding="utf-8", xml_declaration=True)
            loaded = exporters.import_drawio_data(path)
            self.assertEqual(len(loaded["nodes"]), 2)
            self.assertEqual(len(loaded["edges"]), 1)
            self.assertEqual(loaded["nodes"][0]["type"], "decision")
            self.assertEqual(loaded["nodes"][0]["text"], "条件分岐")
            self.assertEqual(loaded["edges"][0]["label"], "はい")

    def test_mermaid_export_escaping(self):
        sample = {
            "nodes": [
                {"id": "a-1", "type": "decision", "text": '値 > "10"\n確認'},
                {"id": "b-2", "type": "process", "text": "完了"},
            ],
            "edges": [
                {"source": "a-1", "target": "b-2", "label": "はい", "arrow": "end", "style": "solid"},
            ],
        }
        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "flow.md")
            exporters.export_mermaid(sample, path)
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            self.assertIn('N_a1{"値 > &quot;10&quot;<br/>確認"}', content)
            self.assertIn('N_a1 -->|"はい"| N_b2', content)

    def test_jwcad_text_sanitization(self):
        self.assertEqual(exporters._sanitize_jwcad_text('幅"100"\r'), "幅”100”")

    def test_icon_ico_is_valid_windows_ico(self):
        ico_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "icon.ico")
        with open(ico_path, "rb") as f:
            data = f.read()
        self.assertGreater(len(data), 22)
        # 正規 Windows ICO ヘッダ (reserved=0, type=1)
        self.assertEqual(data[:4], b"\x00\x00\x01\x00")
        count = int.from_bytes(data[4:6], "little")
        self.assertGreaterEqual(count, 1)


if __name__ == "__main__":
    unittest.main()
