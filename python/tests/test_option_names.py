"""Keyword options of the library are snake_case, as Python's are. Raw operations and ``doc.call`` keep the names of the protocol."""
import pytest

from attentionform_astra import Astra, ValidationError


@pytest.fixture()
def doc(command):
    with Astra(roots=[], command=command) as astra:
        yield astra.create(markdown="Price is 100. price is 100.")


def test_snake_case_options_work(doc):
    doc.replace_text("Price", "Fee", track_changes=True, match_case=True)
    assert [r["kind"] for r in doc.list_revisions()["revisions"]]
    doc.add_paragraph("styled", character_style="Strong", track_changes=True)
    doc.table([["1"]], headers=["a"], header_bold=False)
    assert doc.search("fee", case_sensitive=False)["total"] == 1
    with doc.transaction(dry_run=True) as tx:
        tx.add_paragraph("not kept")
    assert doc.search("not kept")["total"] == 0


@pytest.mark.parametrize("call", [
    lambda d: d.replace_text("Price", "Fee", trackChanges=True),
    lambda d: d.add_paragraph("x", trackChanges=True),
    lambda d: d.search("Price", caseSensitive=True),
    lambda d: d.batch([{"action": "delete", "target": "x"}], dryRun=True),
])
def test_a_camel_case_option_names_the_python_one(doc, call):
    with pytest.raises(ValidationError) as failure:
        call(doc)
    said = f"{failure.value.message} {failure.value.remedy}"
    assert any(name in said for name in ("track_changes", "case_sensitive", "dry_run")), said


def test_raw_operations_keep_the_protocol_names(doc):
    doc.batch([{"action": "replace", "target": "document", "find": "Price", "text": "Fee", "trackChanges": True}])
    assert doc.list_revisions()["revisions"]
