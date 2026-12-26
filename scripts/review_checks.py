#!/usr/bin/env python3
"""Local, read-only DOCX title/annotation checks and teacher register generation.

The default title-field parser supports a common Chinese proposal layout.
Unknown/ambiguous templates require explicit field extraction and manual review.
No school-specific rubric, student data, or Word engine is bundled.
"""
import argparse
from collections import Counter
import json
import re
import sys
import unicodedata
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

def load(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))

def compact(s):
    return re.sub(r"\s+", "", s)

def title_normalized(s):
    # Normalize whitespace and full-width ASCII only; do not erase meaningful
    # punctuation or other Unicode distinctions.
    return compact(s.translate({i: i-0xfee0 for i in range(0xff01,0xff5f)}))

def node_text(node):
    if node.tag == W + "t":
        return node.text or ""
    if node.tag == W + "tab":
        return "\t"
    if node.tag in {W + "br", W + "cr"}:
        return "\n"
    return ""


def inspect(path):
    with ZipFile(path) as z:
        bad = z.testzip()
        if bad:
            raise ValueError(f"corrupt ZIP member: {bad}")
        root = ET.fromstring(z.read("word/document.xml"))
        body = root.find(W + "body")
        if body is None:
            raise ValueError("missing document body")
        paragraphs, flat, starts, ends, refs, errors = [], [], {}, {}, {}, []
        pos = 0
        for pno, para in enumerate(body.iter(W + "p"), 1):
            parts = []
            for el in para.iter():
                if el.tag in {W + "commentRangeStart", W + "commentRangeEnd", W + "commentReference"}:
                    target = {W+"commentRangeStart": starts, W+"commentRangeEnd": ends,
                              W+"commentReference": refs}[el.tag]
                    cid = el.get(W+"id")
                    if cid in target:
                        errors.append(f"duplicate marker {cid}: {el.tag}")
                    target[cid] = (pno, pos)
                else:
                    s = node_text(el)
                    parts.append(s)
                    pos += len(s)
            txt = "".join(parts)
            paragraphs.append({"paragraph": pno, "text": txt})
            flat.append(txt + "\n")
            pos += 1
        text = "".join(flat)
        comments, ids = [], set()
        if "word/comments.xml" in z.namelist():
            cr = ET.fromstring(z.read("word/comments.xml"))
            for c in cr.findall(W+"comment"):
                cid = c.get(W+"id")
                if cid in ids:
                    errors.append(f"duplicate comment id {cid}")
                ids.add(cid)
                a, b = starts.get(cid), ends.get(cid)
                ref = refs.get(cid)
                if ref is None or (a is None) != (b is None) or (a and b and a[1] > b[1]):
                    errors.append(f"invalid anchor/reference for comment {cid}")
                point = a is None and b is None
                anchor = text[a[1]:b[1]] if a and b else ""
                pno = a[0] if a else ref[0] if ref else None
                comments.append({"id": cid, "author": c.get(W+"author", ""),
                                 "text": "\n".join("".join(node_text(n) for n in p.iter()) for p in c.iter(W+"p")),
                                 "anchor": anchor, "paragraph": pno,
                                 "start": a[1] if a else ref[1] if ref else None,
                                 "end": b[1] if b else ref[1] if ref else None, "point": point})
        for cid in set(starts) | set(ends) | set(refs):
            if cid not in ids:
                errors.append(f"orphan comment marker {cid}")
        # This check is limited to main-body text and standard Word comments.
        return {"paragraphs": paragraphs, "comments": comments, "errors": errors,
                "tables": sum(1 for _ in body.iter(W+"tbl")),
                "limitations": "Main-body paragraphs/tables and classic comments only; not visual layout or all Word features."}


def title_fields(path, layout=None):
    """Extract this template's cover and table title; fail closed if ambiguous."""
    layout = layout or {}
    id_label = compact(layout.get("student_id_label", "学号"))
    title_label = compact(layout.get("title_label", "论文题目"))
    cover_end = compact(layout.get("cover_end_label", "学生姓名"))
    form_end_label = compact(layout.get("form_end_label", "开题时间"))
    id_pattern = layout.get("student_id_pattern", r"[A-Za-z0-9][A-Za-z0-9_-]{2,}")
    if not all((id_label, title_label, cover_end, form_end_label)):
        raise ValueError("layout labels must not be empty")
    doc = inspect(path)
    ps = [(p["paragraph"], p["text"].strip()) for p in doc["paragraphs"] if p["text"].strip()]
    sid = [i for i, (_, t) in enumerate(ps) if compact(t).rstrip("：:") == id_label]
    labels = [i for i, (_, t) in enumerate(ps) if compact(t).startswith(title_label)]
    result = {"student_id": None, "cover": None, "form": None, "errors": list(doc["errors"])}
    if len(sid) != 1 or sid[0] + 1 >= len(ps) or not re.fullmatch(id_pattern, compact(ps[sid[0]+1][1])):
        result["errors"].append("学号字段无法唯一识别")
        return result, doc
    boundary = sid[0]
    result["student_id"] = compact(ps[boundary+1][1])
    # Only title labels before student-name and in the identity table; later text is not title data.
    cover_candidates = [i for i in labels if i < boundary]
    form_end = next((i for i in range(boundary+1,len(ps)) if compact(ps[i][1]).startswith(form_end_label)), None)
    form_candidates = [i for i in labels if form_end is not None and boundary < i < form_end]
    for key, candidates, end_prefix, end_cap in (
        ("cover", cover_candidates, cover_end, boundary),
        ("form", form_candidates, form_end_label, form_end),
    ):
        if len(candidates) != 1:
            result["errors"].append(f"{key} title label absent or ambiguous")
            continue
        j = candidates[0]
        end = next((i for i in range(j+1, min(len(ps), end_cap+1)) if compact(ps[i][1]).startswith(end_prefix)), None)
        if end is None:
            result["errors"].append(f"{key} title boundary not found")
            continue
        first = re.sub(r"^" + r"\s*".join(map(re.escape,title_label)) + r"\s*[:：]?\s*", "", ps[j][1])
        parts = ([(ps[j][0], first)] if first else []) + ps[j+1:end]
        title = "".join(t for _, t in parts)
        if not title.strip():
            result["errors"].append(f"{key} title empty")
            continue
        result[key] = {"title": title, "paragraphs": [i for i,_ in parts]}
    return result, doc


def title_batch(roster, paths, layout=None):
    """Read approved title list (student ID -> title) and the actual Word fields."""
    if not isinstance(roster, dict) or not roster or not all(isinstance(k, str) and bool(k.strip()) and k == compact(k) and isinstance(v, str) and v.strip() for k,v in roster.items()):
        raise ValueError("roster must map student ID strings to approved title strings")
    rows, seen = [], Counter()
    for path in paths:
        row = {"file": Path(path).name}
        try:
            fields, doc = title_fields(path, layout)
            row.update(fields)
            sid = fields["student_id"]
            if sid is not None:
                seen[sid] += 1
            approved = roster.get(sid)
            row["approved_title"] = approved
            if approved is None:
                row["errors"].append("学号未匹配权威选题清单")
            for key in ("cover","form"):
                f = row[key]
                if not f or not approved:
                    continue
                f["status"] = "pass" if title_normalized(f["title"]) == title_normalized(approved) else "issue"
                # A comment on a different field cannot satisfy this field. Candidate only:
                # inspect exact wording and Word visibility independently.
                f["matching_title_comment_ids"] = [
                    c["id"] for c in doc["comments"]
                    if c["paragraph"] in f["paragraphs"] and not c["point"] and c["anchor"].strip()
                    and title_normalized(c["anchor"]).replace(title_normalized((layout or {}).get("title_label", "论文题目")), "").strip(":：")
                    and title_normalized(c["anchor"]).replace(title_normalized((layout or {}).get("title_label", "论文题目")), "").strip(":：") in title_normalized(f["title"])
                    and title_normalized(approved) in title_normalized(c["text"])
                    and re.search(r"题目|定题|选题|统一|改为", c["text"])
                ]
                f["missing_anchored_comment"] = f["status"] == "issue" and not f["matching_title_comment_ids"]
            row["scope_review"] = "manual_required"
        except (OSError, ValueError, KeyError, ET.ParseError) as exc:
            row["errors"] = [str(exc)]
        rows.append(row)
    missing = sorted(set(roster)-set(seen))
    duplicates = sorted(k for k,v in seen.items() if v>1)
    complete = bool(rows) and not missing and not duplicates and all(
        not r.get("errors") and all(r.get(k) for k in ("cover","form")) for r in rows)
    comments_complete = complete and not any(
        (r.get(k) or {}).get("missing_anchored_comment",False) for r in rows for k in ("cover","form"))
    return {"files": rows, "expected_students": len(roster), "files_read": len(rows),
            "missing_student_ids": missing, "duplicate_student_ids": duplicates,
            "all_title_fields_checked": complete, "anchored_title_comments_complete": comments_complete,
            "limitations": "只检查两处题目字段和候选批注；正文对象、主题、语义、批注可见性须独立人工核验。"}


def verify(original, output, expected):
    if Path(original).resolve() == Path(output).resolve():
        raise ValueError("original and output must be separate files")
    if not isinstance(expected, list):
        raise ValueError("expected must be a list")
    a, b = inspect(original), inspect(output)
    def signature(c):
        return tuple(c[k] for k in ("author", "text", "anchor", "paragraph", "start", "end", "point"))
    remaining = Counter(signature(c) for c in a["comments"])
    added = []
    for c in b["comments"]:
        sig = signature(c)
        if remaining[sig]:
            remaining[sig] -= 1
        else:
            added.append(c)
    old_missing = sum(remaining.values())
    unmatched = list(added)
    expected_missing = []
    for i, e in enumerate(expected, 1):
        if not isinstance(e, dict) or not isinstance(e.get("text"), str) or not e["text"].strip() or not isinstance(e.get("anchor"), str) or not e["anchor"].strip():
            raise ValueError(f"expected item {i} requires nonempty text and anchor")
        if "paragraph" not in e:
            occurrences = sum(p["text"].count(e["anchor"]) for p in a["paragraphs"])
            if occurrences != 1:
                raise ValueError(f"expected item {i}: ambiguous or absent anchor; provide paragraph")
        else:
            locations = [p for p in a["paragraphs"] if p["paragraph"] == e["paragraph"]]
            if len(locations) != 1 or locations[0]["text"].count(e["anchor"]) != 1:
                raise ValueError(f"expected item {i}: anchor must be unique in specified paragraph; choose a longer anchor")
        match = next((j for j, c in enumerate(unmatched)
                      if c["text"] == e["text"] and c["anchor"] == e["anchor"]
                      and ("paragraph" not in e or c["paragraph"] == e["paragraph"])), None)
        if match is None:
            expected_missing.append(i)
        else:
            unmatched.pop(match)
    body_same = a["paragraphs"] == b["paragraphs"] and a["tables"] == b["tables"]
    ok = body_same and not (a["errors"] or b["errors"] or old_missing or expected_missing or unmatched)
    return {"structural_pass": ok, "body_paragraphs_and_table_count_unchanged": body_same,
            "original_comments": len(a["comments"]), "added_comments": len(added),
            "old_comments_missing_or_changed": old_missing, "expected_unmatched": expected_missing,
            "unexpected_new_count": len(unmatched), "original_errors": a["errors"], "output_errors": b["errors"],
            "limitations": "Not a Word visual/formatting or application-open test; verify separately."}



def summary(data):
    """Build one teacher register from verified current-round review records."""
    if not isinstance(data, dict):
        raise ValueError("summary input must be an object")
    scope = data.get("scope")
    if not isinstance(scope,str) or not scope.strip():
        raise ValueError("scope is required")
    roster, students = data.get("roster"), data.get("students")
    if not isinstance(roster,list) or not roster or not isinstance(students,list):
        raise ValueError("roster and students must be lists; roster must not be empty")
    names = {}
    for r in roster:
        if not isinstance(r,dict) or not all(isinstance(r.get(k),str) and r[k].strip() for k in ("id","name")):
            raise ValueError("roster entries require id and name")
        if r["id"] in names:
            raise ValueError("duplicate roster identity")
        names[r["id"]] = r["name"]
    duplicates = Counter(names.values())
    display = {sid:n if duplicates[n]==1 else f"{n}（{sid}）" for sid,n in names.items()}
    records = {}
    for r in students:
        if not isinstance(r,dict) or r.get("id") not in names or r["id"] in records:
            raise ValueError("unknown or duplicate review identity")
        if r.get("status") not in ("reviewed","unreviewed","partial"):
            raise ValueError("status must be reviewed, unreviewed or partial")
        if r["status"] != "reviewed" and not str(r.get("reason","")).strip():
            raise ValueError("unreviewed/partial record requires reason")
        issues = r.get("issues",[])
        if not isinstance(issues,list) or (r["status"]=="unreviewed" and issues):
            raise ValueError("invalid issues list")
        for i in issues:
            if not isinstance(i,dict) or i.get("severity") not in ("major","ordinary") or not all(isinstance(i.get(k),str) and i[k].strip() for k in ("category","focus","basis")):
                raise ValueError("verified issue requires category, focus, basis, severity")
        records[r["id"]] = r
    groups, priorities, missing = {}, [], []
    count = 0
    for sid in names:
        r = records.get(sid)
        if not r:
            missing.append((display[sid],"无审查记录，待核查"))
            continue
        if r["status"] == "reviewed":
            count += 1
        else:
            missing.append((display[sid],r["reason"]))
        reasons = []
        for i in r.get("issues",[]):
            g = groups.setdefault(i["category"],{"major":False,"names":[],"focus":[]})
            g["major"] |= i["severity"] == "major"
            if display[sid] not in g["names"]:
                g["names"].append(display[sid])
            if i["focus"] not in g["focus"]:
                g["focus"].append(i["focus"])
            if i["severity"]=="major" and i["category"] not in reasons:
                reasons.append(i["category"])
        if reasons:
            priorities.append((display[sid],"；".join(reasons)))
    def cell(s):
        return str(s).replace("|",r"\|").replace("\r"," ").replace("\n"," ")
    def row(*cols):
        return "| "+" | ".join(cell(x) for x in cols)+" |"
    lines=["# 本科毕业论文开题报告审查汇总","",
           f"审查范围：{cell(scope)}。名单 {len(names)} 人，完成 {count} 人，未完整核查 {len(missing)} 人。","",
           "## 一、教师监督汇总表","","| 问题类别 | 涉及学生 | 复审重点 |","| --- | --- | --- |"]
    for category,g in sorted(groups.items(),key=lambda x:not x[1]["major"]):
        lines.append(row(("🔴 " if g["major"] else "")+category,"、".join(g["names"]),"；".join(g["focus"])))
    if not groups:
        lines.append(row("无已核实问题","—","—"))
    lines += ["","## 二、重点监督名单","","| 学生 | 重点监督事项 |","| --- | --- |"]
    lines += [row(*x) for x in priorities] or [row("无","—")]
    lines += ["","## 三、未审查名单（含未完整核查）","","| 学生 | 原因 |","| --- | --- |"]
    lines += [row(*x) for x in missing] or [row("无","—")]
    return "\n".join(lines)+"\n"


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    subs=parser.add_subparsers(dest="command",required=True)
    i=subs.add_parser("inspect"); i.add_argument("file")
    t=subs.add_parser("titles"); t.add_argument("roster"); t.add_argument("directory"); t.add_argument("--layout")
    v=subs.add_parser("verify"); v.add_argument("original"); v.add_argument("output"); v.add_argument("expected")
    s=subs.add_parser("summary"); s.add_argument("records"); s.add_argument("output"); s.add_argument("--overwrite",action="store_true")
    args=parser.parse_args()
    try:
        if args.command=="inspect":
            result=inspect(args.file); ok=not result["errors"]
        elif args.command=="titles":
            paths=sorted(p for p in Path(args.directory).glob("*.docx") if not p.name.startswith("~$"))
            result=title_batch(load(args.roster),paths,load(args.layout) if args.layout else None)
            ok=result["anchored_title_comments_complete"]
        elif args.command=="verify":
            result=verify(args.original,args.output,load(args.expected)); ok=result["structural_pass"]
        else:
            p=Path(args.output)
            output=summary(load(args.records))
            with p.open("w" if args.overwrite else "x",encoding="utf-8") as f:
                f.write(output)
            result={"saved":str(p),"sections":3}; ok=True
        print(json.dumps(result,ensure_ascii=False,indent=2))
        return 0 if ok else 2
    except (OSError,ValueError,KeyError,TypeError,ET.ParseError) as exc:
        print(json.dumps({"error":str(exc)},ensure_ascii=False),file=sys.stderr)
        return 2

if __name__=="__main__":
    sys.exit(main())
