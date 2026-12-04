"""포스터 JSON 검사기: 스키마 검사 + 칸별 분량 예산 검사.

사용법:  python tools/validate.py examples/xxx.poster.json
필요 패키지:  pip install jsonschema
"""
import json
import sys
from pathlib import Path

import jsonschema

ROOT = Path(__file__).resolve().parent.parent
SCHEMA = ROOT / "schema" / "poster.schema.json"

# 국문 기준 글자 수 예산 (prompts/paper_to_poster_json.md 3절과 동일하게 유지)
BUDGET_KO = {
    "abstract": 600,
    "paragraph": 400,
    "paragraph_lead": 160,
    "card_item": 80,
    "caption": 120,
    "summary": 280,
    "finding": 110,
    "future_work": 110,
}
EN_FACTOR = 1.5


def budget_issues(doc):
    factor = EN_FACTOR if doc["language"] == "en" else 1.0
    issues = []

    def check(where, text, key):
        limit = int(BUDGET_KO[key] * factor)
        if len(text) > limit:
            issues.append(f"{where}: {len(text)}자 > 예산 {limit}자")

    check("abstract", doc["abstract"]["text"], "abstract")

    def walk(blocks, path):
        for b in blocks:
            bid = b.get("id", "?")
            if b["type"] == "paragraph":
                check(f"{path}/{bid}", b["text"], "paragraph_lead" if b.get("lead") else "paragraph")
            elif b["type"] == "figure":
                check(f"{path}/{bid}.caption", b["caption"], "caption")
            elif b["type"] == "card":
                for i, it in enumerate(b["items"]):
                    check(f"{path}/{bid}.items[{i}]", it["text"], "card_item")
            elif b["type"] == "subsection":
                walk(b["blocks"], f"{path}/{bid}")

    for s in doc["sections"]:
        walk(s["blocks"], s["id"])

    c = doc["conclusion"]
    check("conclusion.summary", c["summary"], "summary")
    for i, f in enumerate(c["findings"]):
        check(f"conclusion.findings[{i}]", f["text"], "finding")
    check("conclusion.future_work", c["future_work"], "future_work")
    return issues


def main(path):
    doc = json.loads(Path(path).read_text(encoding="utf-8"))
    schema = json.loads(SCHEMA.read_text(encoding="utf-8"))
    errors = list(jsonschema.Draft202012Validator(schema).iter_errors(doc))
    for e in errors:
        print(f"[스키마] {'/'.join(map(str, e.absolute_path)) or '(root)'}: {e.message}")
    issues = [] if errors else budget_issues(doc)
    for i in issues:
        print(f"[분량] {i}")
    todos = [k for k, v in _flatten(doc) if isinstance(v, str) and ("TODO" in v or "확인 필요" in v)]
    for t in todos:
        print(f"[확인] {t}")
    print(f"결과: 스키마 오류 {len(errors)}개, 분량 초과 {len(issues)}개, 확인 필요 {len(todos)}개")
    return 1 if errors or issues else 0


def _flatten(obj, prefix=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from _flatten(v, f"{prefix}.{k}" if prefix else k)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from _flatten(v, f"{prefix}[{i}]")
    else:
        yield prefix, obj


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("사용법: python tools/validate.py <poster.json>")
    sys.exit(main(sys.argv[1]))
