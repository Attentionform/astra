"""Bytes opened with ``open_bytes`` stay in memory: no file of them is left on disk, no history is kept, and no path of the scratch folder shows."""
import os

import pytest

from attentionform_astra import Astra, AstraError


def _left(folder):
    return sorted(os.path.relpath(os.path.join(base, name), folder) for base, _dirs, names in os.walk(folder) for name in names)


@pytest.fixture()
def upload(tmp_path, command):
    with Astra(roots=[str(tmp_path)], command=command) as astra:
        return astra.create(markdown="Contract price is 100.").to_bytes()


def test_nothing_of_the_upload_stays_on_disk(command, upload):
    with Astra(roots=[], command=command) as astra:
        doc = astra.open_bytes(upload, author="Reviewer")
        assert _left(astra._scratch()) == []
        doc.replace_text("100", "90", track_changes=True)
        assert "90" in doc.to_markdown(view="final")
        assert b"PK" == doc.to_bytes()[:2]
        history = doc.history()
        assert history["total_commits"] == 0 and history["original"]["available"] is False, history
        assert astra._scratch() not in str(history)
        assert astra._scratch() not in str(doc.inspect())
        with pytest.raises(AstraError):
            doc.save()
        doc.close()
        assert _left(astra._scratch()) == []


def test_bytes_that_are_no_document_are_refused_and_removed(command):
    with Astra(roots=[], command=command) as astra:
        with pytest.raises(AstraError) as failure:
            astra.open_bytes(b"not a zip")
        assert astra._scratch() not in f"{failure.value.message} {failure.value.remedy}"
        assert _left(astra._scratch()) == []


def test_author_and_validation_apply(command, upload):
    with Astra(roots=[], command=command) as astra:
        doc = astra.open_bytes(upload, author="Reviewer")
        doc.replace_text("100", "90", track_changes=True)
        assert {r["author"] for r in doc.list_revisions()["revisions"]} == {"Reviewer"}
        doc.validate()  # raises ValidationError when the document is not valid


def test_errors_have_their_class_and_one_place_for_the_remedy(command):
    from attentionform_astra import BatchError, SandboxError, ValidationError

    with Astra(roots=[], command=command) as astra:
        doc = astra.create()
        with pytest.raises(SandboxError):
            doc.save("out.docx")
        with pytest.raises(SandboxError):
            astra.open("in.docx")
        with pytest.raises(ValidationError):
            astra.open_bytes(b"")
        with pytest.raises(BatchError) as failure:
            doc.table([["only-one"]], headers=["A", "B"])
        assert "equal lengths" in failure.value.remedy
        assert "Remedy:" not in failure.value.message


def test_a_sanitized_copy_never_closes_the_callers_document(command, upload):
    from attentionform_astra import NeedsChoiceError

    with Astra(roots=[], command=command, max_documents=1) as astra:
        doc = astra.open_bytes(upload)
        doc.replace_text("100", "90", track_changes=True)
        with pytest.raises(NeedsChoiceError) as refused:
            doc.sanitized_copy()
        assert refused.value.details["required_options"] == ["revisions"]
        data, report = doc.sanitized_copy(profile="recipient")
        assert data[:2] == b"PK" and report["kept"]["revisions"] == 0
        assert doc.list_revisions()["revisions"], "the document itself is unchanged and still open"
        assert _left(astra._scratch()) == []


def test_errors_name_what_a_python_caller_can_do(command, tmp_path):
    with Astra(roots=[str(tmp_path)], command=command) as astra:
        doc = astra.create(markdown="Text.")
        with pytest.raises(AstraError) as failure:
            doc.batch([{"action": "comment", "operation": "reply", "commentId": 99, "text": "x"}])
        with pytest.raises(AstraError) as outside:
            astra.open(str(tmp_path.parent / "elsewhere.docx"))
        for error in (failure.value, outside.value):
            said = f"{error.message} {error.remedy}"
            for word in ("inspect_document", "search_content", "open_document", "execute_batch", "--allowed-dir", "ASTRA_EXTRA_DOC_ROOTS"):
                assert word not in said, said
        assert "roots" in outside.value.remedy


def test_library_words_reach_every_part_of_an_error(command, upload):
    with Astra(roots=[], command=command) as astra:
        doc = astra.open_bytes(upload)
        with pytest.raises(AstraError) as failed:
            doc.batch([{"action": "replace", "target": "no_such_id", "text": "x"}])
        with pytest.raises(AstraError) as copy:
            doc.sanitized_copy(profile="bogus")
        for error in (failed.value, copy.value):
            said = f"{error.message} {error.remedy} {error.details}"
            for word in ("inspect_document", "search_content", "sanitize_copy", "tool schema"):
                assert word not in said, said


def test_an_error_keeps_the_text_it_quotes(command):
    needle = "Remedy: the buyer may use save_document"
    with Astra(roots=[], command=command) as astra:
        doc = astra.create(markdown="Text.")
        with pytest.raises(AstraError) as failed:
            doc.batch([{"action": "replace", "target": "document", "find": needle, "text": "x"}])
        assert needle in failed.value.message and "the buyer" not in (failed.value.remedy or "")
