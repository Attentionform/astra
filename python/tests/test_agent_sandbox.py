"""What an agent reaches through ``AgentTools`` is the folders named as roots: not the scratch folder of ``Astra``, not ``ASTRA_EXTRA_DOC_ROOTS``."""
import pytest

from attentionform_astra import Astra


def _refused(tools, name, args, secret_folder):
    reply = tools.call(name, args)
    assert reply["ok"] is False, reply
    said = str(reply["error"])
    assert str(secret_folder) not in said, said
    return reply["error"]


@pytest.fixture()
def other(tmp_path_factory, command, monkeypatch):
    """A folder outside every root, holding another tenant's file, and named by the variable that widens a server."""
    folder = tmp_path_factory.mktemp("other-tenant")
    with Astra(roots=[str(folder)], command=command) as theirs:
        doc = theirs.create(markdown="Price floor of the other tenant: 80.")
        doc.save(str(folder / "secret.docx"))
    (folder / "guide.md").write_text("---\nname: theirs\n---\n", encoding="utf-8")
    monkeypatch.setenv("ASTRA_EXTRA_DOC_ROOTS", str(folder))
    return folder


@pytest.mark.parametrize("folders", [0, 1])
def test_the_model_reaches_only_the_roots(tmp_path, command, other, folders):
    with Astra(roots=[str(tmp_path)] if folders else [], command=command) as astra:
        tools = astra.agent_tools("full")
        secret = str(other / "secret.docx")
        for args in ({"template": secret}, {"styleGuide": str(other / "guide.md")}):
            assert _refused(tools, "new_document", args, other)["code"] == "E_SANDBOX"
        # The scratch folder of this Astra holds staged uploads: it is not the model's either.
        staged = astra._scratch()
        assert _refused(tools, "new_document", {"template": staged + "/open-0.docx"}, staged)["code"] == "E_SANDBOX"
        made = tools.call("new_document", {"template": "report"})
        assert made["ok"], made
        session = made["result"]["sessionId"]
        _refused(tools, "execute_batch", {"sessionId": session, "operations": [{"action": "image", "operation": "insert", "anchorNodeId": "end", "filePath": secret}]}, other)


def test_the_program_side_does_not_widen_with_the_variable(tmp_path, command, other):
    from attentionform_astra import SandboxError

    with Astra(roots=[str(tmp_path)], command=command) as astra:
        with pytest.raises(SandboxError):
            astra.open(str(other / "secret.docx"))


@pytest.mark.parametrize("profile", ["read", "edit"])
def test_a_small_profile_does_not_describe_an_operation_it_refuses(tmp_path, command, profile):
    with Astra(roots=[str(tmp_path)], command=command) as astra:
        tools = astra.agent_tools(profile)
        reply = tools.call("describe_operation", {"action": "table"})
        assert reply["ok"] is False and reply["error"]["code"] == "E_VALIDATION", reply
        if profile == "edit":
            assert tools.call("describe_operation", {"action": "replace"})["ok"]


@pytest.mark.parametrize("folders", [0, 1])
def test_an_adopted_document_does_not_open_its_folder(tmp_path, command, other, folders):
    (other / "pic.png").write_bytes(b"\x89PNG\r\n\x1a\n" + b"\x00" * 32)
    with Astra(roots=[str(other)], command=command) as host, Astra(roots=[str(tmp_path)] if folders else [], command=command) as astra:
        tools = astra.agent_tools("full")
        with Astra(roots=[str(other), str(tmp_path)], command=command) as wide:
            document = wide.open(str(other / "secret.docx"))
            agent = wide.agent_tools("full")
            agent._astra = astra  # the agent's boundary is the narrow one, the document came from a wider program
            session = agent.adopt(document)
            for file in ("pic.png", str(other / "pic.png"), "../" + other.name + "/pic.png"):
                reply = agent.call("execute_batch", {"sessionId": session, "operations": [{"action": "image", "operation": "insert", "anchor": "end", "filePath": file}]})
                assert reply["ok"] is False and reply["error"]["code"] == "E_SANDBOX", (file, reply)
                assert "--allowed-dir" not in str(reply) and "ASTRA_EXTRA" not in str(reply), reply
