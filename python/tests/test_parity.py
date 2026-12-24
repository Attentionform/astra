"""Cross-language parity (row 45): the cases of tests/parity/cases.json, run here and by tests/unit/parity-fixtures.test.ts, must give the same documents."""
import copy
import json
import re
from pathlib import Path

import pytest

from attentionform_astra import BatchError

CASES = json.loads((Path(__file__).resolve().parents[2] / "tests" / "parity" / "cases.json").read_text(encoding="utf-8"))["cases"]


FLAGS = re.compile(r"\s*\|\s*(\[[^\]]*\])?\s*$")


def _snake(options):
    """The shared cases name options as the protocol does; the Python methods take snake_case."""
    return {re.sub(r"[A-Z]", lambda m: "_" + m.group(0).lower(), key): value for key, value in options.items()}


def rows(doc):
    """[style, text] for each row of `inspect`: the first five columns are fixed, the rest is the text and the flags."""
    out = []
    for line in doc.inspect().splitlines():
        parts = line.split(" | ", 5)
        if len(parts) == 6 and parts[1].strip().isdigit():
            out.append([parts[4].strip(), FLAGS.sub("", parts[5]).strip()])
    return out


def resolve(doc, value):
    """`{"search": q}` stands for the id of the first hit of q, in any operation."""
    if isinstance(value, dict) and set(value) == {"search"}:
        return doc.search(value["search"])["matches"][0]["id"]
    if isinstance(value, dict):
        return {k: resolve(doc, v) for k, v in value.items()}
    if isinstance(value, list):
        return [resolve(doc, v) for v in value]
    return value


def subset(actual, expected):
    return all(actual.get(k) == v for k, v in _snake(expected).items())


@pytest.mark.parametrize("case", CASES, ids=[c["name"] for c in CASES])
def test_case(astra, case):
    doc = astra.create(markdown=case["markdown"])
    for step in case["steps"]:
        kind = step["do"]
        if kind == "replace_text":
            doc.replace_text(step["find"], step["text"])
        elif kind == "add_paragraph":
            doc.add_paragraph(step["text"])
        elif kind == "add_heading":
            doc.add_heading(step["text"], level=step["level"])
        elif kind == "table":
            doc.table(step["rows"], headers=step.get("headers"))
        elif kind == "delete_search":
            doc.delete(doc.search(step["query"])["matches"][0]["id"])
        elif kind == "batch":
            result = doc.batch(resolve(doc, copy.deepcopy(step["operations"])))
            if "result" in step:
                assert subset(result, step["result"]), (result, step["result"])
        elif kind == "search_total":
            assert doc.search(step["query"], **_snake(step.get("options", {})))["total"] == step["total"], step
        elif kind == "expect_error":
            before = rows(doc)
            with pytest.raises(BatchError) as caught:
                doc.batch(copy.deepcopy(step["operations"]))
            assert caught.value.code == step["code"]
            assert rows(doc) == before
        else:  # pragma: no cover
            raise AssertionError(f"unknown step {kind}")
    assert rows(doc) == case["rows"]
    assert doc.validate()["validation"]["valid"] is True  # every case ends in a file that passes the Office schema
    doc.close()


def test_a_pdf_export_makes_a_pdf_of_the_document(astra):
    import shutil

    if not (shutil.which("soffice") or shutil.which("libreoffice")):
        pytest.skip("PDF export needs LibreOffice (or Word on Windows)")
    doc = astra.create(markdown="# Report\n\nText for the page.\n")
    out = astra.work / "report.pdf"
    doc.to_pdf(str(out))
    assert out.read_bytes()[:5] == b"%PDF-"
