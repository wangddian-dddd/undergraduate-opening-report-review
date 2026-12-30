"""Synthetic regression tests only; no real student reports."""
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
try:
    import review_checks as rc
except ImportError:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import review_checks as rc

W = rc.W


def make_doc(path, cover, form, comments=(), sid="S-001", layout=None):
    layout = layout or {}
    labels = [layout.get("title_label", "论文题目"), layout.get("cover_end_label", "学生姓名"),
              layout.get("student_id_label", "学号"), layout.get("form_end_label", "开题时间")]
    root = ET.Element(W + "document"); body = ET.SubElement(root, W + "body")
    pars = [labels[0], *cover, labels[1], "学生甲", labels[2], sid, labels[0], form, labels[3], "正文研究对象"]
    pos = {"cover": 2, "form": len(pars) - 2}
    cr = ET.Element(W + "comments")
    for n, text in enumerate(pars, 1):
        p = ET.SubElement(body, W + "p")
        selected = [(i, c) for i, (k, c) in enumerate(comments) if pos[k] == n]
        for i, c in selected:
            ET.SubElement(p, W + "commentRangeStart", {W + "id": str(i)})
        ET.SubElement(ET.SubElement(p, W + "r"), W + "t").text = text
        for i, c in selected:
            ET.SubElement(p, W + "commentRangeEnd", {W + "id": str(i)})
            ET.SubElement(ET.SubElement(p, W + "r"), W + "commentReference", {W + "id": str(i)})
            e = ET.SubElement(cr, W + "comment", {W + "id": str(i), W + "author": "指导教师"})
            ET.SubElement(ET.SubElement(ET.SubElement(e, W + "p"), W + "r"), W + "t").text = c
    with ZipFile(path, "w") as z:
        z.writestr("word/document.xml", ET.tostring(root))
        z.writestr("word/comments.xml", ET.tostring(cr))


class TestReview(unittest.TestCase):
    def test_titles_and_comments(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "synthetic.docx"
            roster = {"S-001": "A公司员工培训研究"}
            msg = "请统一为已定题目《A公司员工培训研究》。"
            make_doc(p, ["B公司", "员工培训研究"], "B公司员工培训研究", [("form", msg)])
            r = rc.title_batch(roster, [p])
            self.assertEqual(r["files"][0]["cover"]["status"], "issue")
            self.assertTrue(r["files"][0]["cover"]["missing_anchored_comment"])
            self.assertFalse(r["files"][0]["form"]["missing_anchored_comment"])
            self.assertFalse(r["anchored_title_comments_complete"])
            make_doc(p, ["B公司", "员工培训研究"], "B公司员工培训研究", [("cover", msg), ("form", msg)])
            self.assertTrue(rc.title_batch(roster, [p])["anchored_title_comments_complete"])
            # Fullwidth and whitespace may differ; no mismatch.
            make_doc(p, ["Ａ 公司", "员工培训研究"], "A公司员工培训研究")
            self.assertEqual(rc.title_batch(roster, [p])["files"][0]["cover"]["status"], "pass")
            self.assertFalse(rc.title_batch({**roster, "S-002": "例题"}, [p])["all_title_fields_checked"])
            self.assertFalse(rc.title_batch(roster, [p, p])["all_title_fields_checked"])

    def test_custom_layout_and_verify(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "before.docx"; q = Path(d) / "after.docx"
            layout = {"student_id_label": "编号", "title_label": "毕业论文题目", "cover_end_label": "姓名", "form_end_label": "日期"}
            make_doc(p, ["B公司员工培训研究"], "A公司员工培训研究", layout=layout)
            self.assertFalse(rc.title_batch({"S-001": "A公司员工培训研究"}, [p])["all_title_fields_checked"])
            msg = "请统一为已定题目《A公司员工培训研究》。"
            make_doc(q, ["B公司员工培训研究"], "A公司员工培训研究", [("cover", msg)], layout=layout)
            self.assertTrue(rc.title_batch({"S-001": "A公司员工培训研究"}, [q], layout)["anchored_title_comments_complete"])
            self.assertTrue(rc.verify(p, q, [{"text": msg, "anchor": "B公司员工培训研究"}])["structural_pass"])

    def test_summary(self):
        issue = {"category": "已定题目不一致", "severity": "major", "focus": "按清单统一", "basis": "封面第2段"}
        data = {"scope": "虚构初审", "roster": [{"id": "S-001", "name": "学生甲"}, {"id": "S-002", "name": "学生乙"}, {"id": "S-003", "name": "学生丙"}],
                "students": [{"id": "S-001", "status": "reviewed", "issues": [issue, issue]},
                             {"id": "S-002", "status": "reviewed", "issues": [issue]}]}
        s = rc.summary(data)
        self.assertIn("学生甲、学生乙", s)
        self.assertIn("学生丙 | 无审查记录", s)
        self.assertEqual(s.count("## "), 3)
        self.assertIn("完成 2 人", s)
        with self.assertRaises(ValueError):
            rc.summary({**data, "students": [{"id": "UNKNOWN", "status": "reviewed"}]})

    def test_audit_concept_alignment_and_mechanical_screens(self):
        payload = {
            "mode": "special",
            "scope": ["topic", "literature", "references", "schedule"],
            "approved_title": "A公司新生代员工培训管理优化研究",
            "opening_date": "2027年1月9日",
            "reference_year": 2026,
            "segments": {
                "background": "背景文字",
                "literature": "张三（2024）研究了员工培训需求与效果。",
                "meaning": "研究内容与意义",
            },
            "references": [
                "张三. 企业员工培训研究[J]. 管理学报, 2024, 21(3): 10-18.",
                "[2] 李四。A公司新生代员工培训管理优化研究[D]. 河北: 某大学, 2025.\n[4] 王五. 培训策略[J]. 北京: 某刊, 2023(5).",
            ],
            "schedule": [
                "2026年11月，查阅文献并确定框架。",
                "2027年2月，发放问卷并整理数据。",
            ],
            "checks": {
                "topic": {"status": "pass", "basis": "题目一致"},
                "literature": {"status": "issue", "basis": "综述人群偷换为Z世代"},
                "references": {"status": "issue", "basis": "存在漏编与同题论文"},
                "schedule": {"status": "issue", "basis": "起始时间早于开题时间"},
            },
            "detail_checks": {
                "approved_title": {
                    "status": "pass", "basis": "两处题名一致", "source": "合成清单",
                    "approved_title": "A公司新生代员工培训管理优化研究",
                    "cover_title": "A公司新生代员工培训管理优化研究",
                    "form_title": "A公司新生代员工培训管理优化研究",
                    "identity_match": True, "scope_match": True,
                },
                "concept_alignment": {
                    "status": "issue",
                    "basis": "综述将新生代偷换为Z世代，且只写了培训需求一个环节",
                    "disposition": "new",
                    "comment": "题目研究A公司新生代员工培训管理，综述请统一群体范围并覆盖培训主要环节。",
                    "locks": {
                        "context_or_theory": "",
                        "object": "A公司+新生代员工",
                        "topic": "培训管理",
                        "action": "优化研究",
                    },
                    "aligned": {
                        "literature": "issue",
                        "references": "issue",
                        "goals": "pass",
                        "outline": "pass",
                        "method": "pass",
                        "sampling_reach": "issue",
                    },
                },
                "citation": {
                    "status": "pass",
                    "basis": "正文引用已匹配",
                    "checked_citations": [{"source": "张三（2024）", "match": "matched", "basis": "对应第1条"}],
                },
            },
        }
        res = rc.audit(payload)
        self.assertTrue(res["coverage"]["record_complete"])
        refs = res["references"]
        self.assertEqual(refs["multiline_paragraph_inputs"], [2])
        self.assertEqual(refs["unnumbered_entries"], [1])
        self.assertEqual(refs["numbering_mismatches"], [{"entry": 3, "found": 4, "expected": 3}])
        self.assertEqual(refs["d_format_candidates"], [2])
        self.assertEqual(refs["punctuation_candidates"], [2])
        self.assertEqual(refs["same_title_candidates"], [2])
        self.assertEqual(refs["j_format_candidates"], [3])
        self.assertEqual(len(res["schedule"]["time_inversion_candidates"]), 1)

        # Passing concept_alignment cannot have an "issue" in aligned sub-items.
        bad = json.loads(json.dumps(payload)) if "json" in globals() else {
            **payload,
            "detail_checks": {
                **payload["detail_checks"],
                "concept_alignment": {
                    **payload["detail_checks"]["concept_alignment"],
                    "status": "pass",
                },
            },
        }
        self.assertIn("concept_alignment", rc.audit(bad)["coverage"]["detail_invalid"])


if __name__ == "__main__":
    unittest.main()
