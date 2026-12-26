"""Synthetic regression tests only; no real student reports."""
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
try:
    import review_checks as rc
except ImportError:
    sys.path.insert(0,str(Path(__file__).resolve().parent))
    import review_checks as rc

W=rc.W

def make_doc(path,cover,form,comments=(),sid="S-001",layout=None):
    layout=layout or {}
    labels=[layout.get("title_label","论文题目"),layout.get("cover_end_label","学生姓名"),
            layout.get("student_id_label","学号"),layout.get("form_end_label","开题时间")]
    root=ET.Element(W+"document"); body=ET.SubElement(root,W+"body")
    pars=[labels[0],*cover,labels[1],"学生甲",labels[2],sid,labels[0],form,labels[3],"正文研究对象"]
    pos={"cover":2,"form":len(pars)-2}
    cr=ET.Element(W+"comments")
    for n,text in enumerate(pars,1):
        p=ET.SubElement(body,W+"p")
        selected=[(i,c) for i,(k,c) in enumerate(comments) if pos[k]==n]
        for i,c in selected:
            ET.SubElement(p,W+"commentRangeStart",{W+"id":str(i)})
        ET.SubElement(ET.SubElement(p,W+"r"),W+"t").text=text
        for i,c in selected:
            ET.SubElement(p,W+"commentRangeEnd",{W+"id":str(i)})
            ET.SubElement(ET.SubElement(p,W+"r"),W+"commentReference",{W+"id":str(i)})
            e=ET.SubElement(cr,W+"comment",{W+"id":str(i),W+"author":"指导教师"})
            ET.SubElement(ET.SubElement(ET.SubElement(e,W+"p"),W+"r"),W+"t").text=c
    with ZipFile(path,"w") as z:
        z.writestr("word/document.xml",ET.tostring(root))
        z.writestr("word/comments.xml",ET.tostring(cr))

class TestReview(unittest.TestCase):
    def test_titles_and_comments(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"synthetic.docx"
            roster={"S-001":"A公司员工培训研究"}
            msg="请统一为已定题目《A公司员工培训研究》。"
            make_doc(p,["B公司","员工培训研究"],"B公司员工培训研究",[("form",msg)])
            r=rc.title_batch(roster,[p])
            self.assertEqual(r["files"][0]["cover"]["status"],"issue")
            self.assertTrue(r["files"][0]["cover"]["missing_anchored_comment"])
            self.assertFalse(r["files"][0]["form"]["missing_anchored_comment"])
            self.assertFalse(r["anchored_title_comments_complete"])
            make_doc(p,["B公司","员工培训研究"],"B公司员工培训研究",[("cover",msg),("form",msg)])
            self.assertTrue(rc.title_batch(roster,[p])["anchored_title_comments_complete"])
            # Fullwidth and whitespace may differ; no mismatch.
            make_doc(p,["Ａ 公司","员工培训研究"],"A公司员工培训研究")
            self.assertEqual(rc.title_batch(roster,[p])["files"][0]["cover"]["status"],"pass")
            self.assertFalse(rc.title_batch({**roster,"S-002":"例题"},[p])["all_title_fields_checked"])
            self.assertFalse(rc.title_batch(roster,[p,p])["all_title_fields_checked"])
    def test_custom_layout_and_verify(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"before.docx"; q=Path(d)/"after.docx"
            layout={"student_id_label":"编号","title_label":"毕业论文题目","cover_end_label":"姓名","form_end_label":"日期"}
            make_doc(p,["B公司员工培训研究"],"A公司员工培训研究",layout=layout)
            self.assertFalse(rc.title_batch({"S-001":"A公司员工培训研究"},[p])["all_title_fields_checked"])
            msg="请统一为已定题目《A公司员工培训研究》。"
            make_doc(q,["B公司员工培训研究"],"A公司员工培训研究",[("cover",msg)],layout=layout)
            self.assertTrue(rc.title_batch({"S-001":"A公司员工培训研究"},[q],layout)["anchored_title_comments_complete"])
            self.assertTrue(rc.verify(p,q,[{"text":msg,"anchor":"B公司员工培训研究"}])["structural_pass"])
    def test_summary(self):
        issue={"category":"已定题目不一致","severity":"major","focus":"按清单统一","basis":"封面第2段"}
        data={"scope":"虚构初审","roster":[{"id":"S-001","name":"学生甲"},{"id":"S-002","name":"学生乙"},{"id":"S-003","name":"学生丙"}],
              "students":[{"id":"S-001","status":"reviewed","issues":[issue,issue]},
                          {"id":"S-002","status":"reviewed","issues":[issue]}]}
        s=rc.summary(data)
        self.assertIn("学生甲、学生乙",s)
        self.assertIn("学生丙 | 无审查记录",s)
        self.assertEqual(s.count("## "),3)
        self.assertIn("完成 2 人",s)
        with self.assertRaises(ValueError):
            rc.summary({**data,"students":[{"id":"UNKNOWN","status":"reviewed"}]})

if __name__=="__main__":
    unittest.main()
