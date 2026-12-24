"""The exception class of an error body, by its engine code. Needs no ``astra`` program."""
from __future__ import annotations

import attentionform_astra
from attentionform_astra.errors import error_from_body


def test_render_failure_has_its_own_class():
    error = error_from_body({"code": "E_RENDER", "message": "PDF render failed", "remedy": "Retry."})
    assert type(error).__name__ == "RenderError"
    assert isinstance(error, attentionform_astra.RenderError)
    assert error.code == "E_RENDER"
    assert error.remedy == "Retry."
