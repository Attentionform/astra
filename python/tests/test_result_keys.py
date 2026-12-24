"""Result keys are snake_case, acronyms too, and a map keyed by data keeps its keys."""
import asyncio

from attentionform_astra import AsyncAstra, ValidationError
from attentionform_astra.errors import snake_keys


def test_acronyms_and_data_maps():
    assert snake_keys({"removedRSIDs": 1, "purgedPII": 2, "toonText": "x"}) == {"removed_rsids": 1, "purged_pii": 2, "toon_text": "x"}
    assert snake_keys({"properties": {"client": {"firstName": "A"}}, "byKind": {"moveFrom": 1}}) == {"properties": {"client": {"firstName": "A"}}, "by_kind": {"moveFrom": 1}}


def test_an_async_transaction_takes_snake_case(command):
    async def run():
        async with AsyncAstra(roots=[], command=command) as astra:
            doc = await astra.create(markdown="Price is 100.")
            async with doc.transaction() as tx:
                tx.replace_text("100", "90", track_changes=True)
            assert (await doc.list_revisions())["revisions"]
            try:
                doc.transaction().replace_text("90", "80", trackChanges=True)
            except ValidationError as err:
                assert "track_changes" in str(err)
            else:
                raise AssertionError("a camelCase keyword was accepted")

    asyncio.run(run())
