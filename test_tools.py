"""Unit tests for the Doc & Media Toolbox. Run: python3 -m unittest -v"""
import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

from docmedia_tools import (
    image_resize_batch,
    outline_to_pptx,
    table_to_excel,
    video_probe_and_trim,
)
import server

OUTLINE = {
    "title": "Quarterly Business Review",
    "subtitle": "Q4 results and next-quarter plan",
    "author": "DocMedia Demo",
    "sections": [
        {"title": "Highlights",
         "bullets": ["Revenue grew 18% quarter over quarter",
                     {"text": "Enterprise segment led growth", "level": 1},
                     "Churn fell to a record low"],
         "metrics": [{"label": "Revenue", "value": "$1.24M"},
                     {"label": "Active users", "value": "48,210"},
                     {"label": "Churn", "value": "1.8%"}],
         "notes": "Open with the headline numbers."},
        {"title": "Regional breakdown",
         "bullets": ["North region outperformed plan"],
         "table": {"headers": ["Region", "Revenue", "Growth"],
                   "rows": [["North", 520000, "22%"], ["South", 410000, "14%"],
                            ["West", 310000, "9%"]]}},
        {"title": "Next quarter", "bullets": ["Ship self-serve onboarding",
                                            "Expand support hours"]},
    ],
}


class ToolboxTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="docmedia-test-"))

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_outline_to_pptx(self):
        out = self.tmp / "deck.pptx"
        result = outline_to_pptx(OUTLINE, str(out))
        self.assertTrue(out.is_file())
        # cover + agenda + 3 sections + 1 table slide + closing
        self.assertEqual(result["slides"], 7)
        self.assertEqual(result["aspect_ratio"], "16:9")
        self.assertGreater(result["size_bytes"], 5000)
        from pptx import Presentation
        prs = Presentation(str(out))
        self.assertEqual(len(prs.slides._sldIdLst), 7)
        self.assertAlmostEqual(prs.slide_width / prs.slide_height, 16 / 9, places=2)

    def test_outline_validation(self):
        with self.assertRaises(ValueError):
            outline_to_pptx({"sections": [{"title": "x"}]}, str(self.tmp / "a.pptx"))
        with self.assertRaises(ValueError):
            outline_to_pptx(OUTLINE, str(self.tmp / "a.txt"))

    def test_table_to_excel_object_rows(self):
        out = self.tmp / "report.xlsx"
        data = [{"Region": "North", "Revenue": 520000, "Growth": 0.22},
                {"Region": "South", "Revenue": 410000, "Growth": 0.14}]
        result = table_to_excel(data, str(out), sheet_name="Q4", title="Q4 by region")
        self.assertTrue(out.is_file())
        self.assertEqual((result["rows"], result["columns"]), (2, 3))
        from openpyxl import load_workbook
        ws = load_workbook(str(out))["Q4"]
        self.assertEqual(ws["A1"].value, "Q4 by region")
        self.assertEqual(ws["A2"].value, "Region")
        self.assertEqual(ws.freeze_panes, "A3")
        self.assertIsNotNone(ws.auto_filter.ref)

    def test_table_to_excel_headers_rows(self):
        out = self.tmp / "plain.xlsx"
        result = table_to_excel(
            {"headers": ["Name", "Score"], "rows": [["Ada", 98], ["Bo", 87]]},
            str(out))
        self.assertEqual(result["headers"], ["Name", "Score"])
        from openpyxl import load_workbook
        ws = load_workbook(str(out)).active
        self.assertEqual(ws["B3"].value, 87)
        self.assertEqual(ws.freeze_panes, "A2")

    @unittest.skipUnless(shutil.which("ffmpeg"), "ffmpeg required")
    def test_video_probe_and_trim(self):
        src = self.tmp / "src.mp4"
        subprocess.run(
            ["ffmpeg", "-y", "-f", "lavfi", "-i",
             "testsrc=duration=4:size=320x240:rate=15",
             "-f", "lavfi", "-i", "sine=frequency=440:duration=4",
             "-c:v", "libx264", "-pix_fmt", "yuv420p", "-c:a", "aac",
             "-shortest", str(src)],
            capture_output=True, check=True, timeout=120)
        out = self.tmp / "clip.mp4"
        result = video_probe_and_trim(str(src), 1, 3, str(out))
        self.assertTrue(out.is_file())
        self.assertIn(result["method"], ("stream_copy_lossless", "reencode"))
        self.assertEqual(result["source"]["width"], 320)
        self.assertAlmostEqual(result["output"]["duration_seconds"], 2.0, delta=0.6)
        with self.assertRaises(ValueError):
            video_probe_and_trim(str(src), 3, 1, str(self.tmp / "bad.mp4"))

    def test_image_resize_batch(self):
        from PIL import Image
        srcs = []
        for i, color in enumerate([(200, 60, 60), (60, 120, 200)]):
            p = self.tmp / f"img{i}.png"
            Image.new("RGBA", (800, 600), color + (255,)).save(p)
            srcs.append(str(p))
        result = image_resize_batch(srcs + [str(self.tmp / "missing.png")],
                                    str(self.tmp / "out"), width=400,
                                    output_format="JPEG")
        self.assertEqual(result["converted"], 2)
        self.assertEqual(result["failed"], 1)
        for entry in result["files"]:
            self.assertEqual(entry["output_size"], [400, 300])
            self.assertEqual(entry["format"], "JPEG")
            self.assertTrue(Path(entry["output_path"]).is_file())

    def test_server_jsonrpc(self):
        init = server.handle({"jsonrpc": "2.0", "id": 1, "method": "initialize",
                              "params": {"protocolVersion": "2024-11-05"}})
        self.assertEqual(init["result"]["serverInfo"]["name"], "doc-media-toolbox")
        listing = server.handle({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
        names = [t["name"] for t in listing["result"]["tools"]]
        self.assertEqual(names, ["outline_to_pptx", "table_to_excel",
                                 "video_probe_and_trim", "image_resize_batch"])
        for tool in listing["result"]["tools"]:
            self.assertEqual(tool["inputSchema"]["type"], "object")
        out = self.tmp / "via-mcp.xlsx"
        call = server.handle({"jsonrpc": "2.0", "id": 3, "method": "tools/call",
                              "params": {"name": "table_to_excel", "arguments": {
                                  "data": {"headers": ["A"], "rows": [[1]]},
                                  "output_path": str(out)}}})
        self.assertFalse(call["result"]["isError"])
        self.assertTrue(out.is_file())
        self.assertEqual(json.loads(call["result"]["content"][0]["text"])["rows"], 1)
        unknown = server.handle({"jsonrpc": "2.0", "id": 4, "method": "tools/call",
                                 "params": {"name": "nope", "arguments": {}}})
        self.assertEqual(unknown["error"]["code"], -32602)
        self.assertIsNone(server.handle(
            {"jsonrpc": "2.0", "method": "notifications/initialized"}))


if __name__ == "__main__":
    unittest.main(verbosity=2)
