"""正式提交稿不得包含内部证据标注；隔离数据，不访问网络。"""
import copy
import sys
import tempfile
import unittest
from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import meeting_docx
import weekly_minutes_docx
from formal_output import formal_text

FORBIDDEN = ("【实证", "【估算", "【常识", "逐字稿00:", "[source:")


def document_text(path):
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs]
    parts.extend(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    return "\n".join(parts)


class FormalOutputTest(unittest.TestCase):
    def test_text_cleanup_preserves_business_content(self):
        source = "【实证｜逐字稿00:47:43—00:49:46】已完成验收[source: transcript.txt:00:47:43]"
        self.assertEqual(formal_text(source), "已完成验收")

    def test_weekly_docx_has_no_evidence_annotations(self):
        content = copy.deepcopy(weekly_minutes_docx.SAMPLE_CONTENT)
        marker = "【实证｜逐字稿00:47:43—00:49:46】"
        content["agenda"][0] = marker + content["agenda"][0]
        content["sections"][0]["paragraphs"][0] += "[source: transcript.txt:00:47:43]"
        content["action_items"][0]["事项"] = "【估算｜逐字稿00:50:00—00:51:00】" + content["action_items"][0]["事项"]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "weekly.docx"
            weekly_minutes_docx.build_weekly_minutes(content, path)
            text = document_text(path)
            for token in FORBIDDEN:
                self.assertNotIn(token, text)
            self.assertIn("协调推进新增项目验收计划", text)

    def test_regular_docx_has_no_evidence_annotations(self):
        data = {
            "客户": "甲方A", "标题": "甲方A项目会议纪要",
            "会议时间": "2026-11-15", "会议地点": "线上", "主持人": "主持人",
            "与会者": "与会者", "议程": ["【实证｜逐字稿00:47:43—00:49:46】复盘项目"],
            "决议": ["完成阶段验收[source: transcript.txt:00:47:43]"], "补充决议": [],
            "行动项": [{"内容": "【常识】提交验收材料", "责任人": "负责人", "追踪人": "追踪人", "完成时限": "2026-11-20", "备注": ""}],
            "整理人": "项目组", "抄送": "相关部门",
        }
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "regular.docx"
            meeting_docx.build_minutes(data, str(path))
            text = document_text(path)
            for token in FORBIDDEN:
                self.assertNotIn(token, text)
            self.assertIn("完成阶段验收", text)
            self.assertIn("提交验收材料", text)


if __name__ == "__main__":
    unittest.main()
