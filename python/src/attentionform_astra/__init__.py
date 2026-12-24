"""ASTra for Python: read, edit, review and lay out Word (.docx) files, and give the same tools to an AI agent.

>>> from attentionform_astra import Astra
>>> with Astra() as astra, astra.open("report.docx") as doc:    # doctest: +SKIP
...     doc.replace_text("Q3", "Q4")
...     doc.save()
"""
from .agent import AgentTools
from .aio import AsyncAstra, AsyncDocument, AsyncTransaction
from .astra import Astra
from .document import Document, Transaction
from .errors import (
    AstraError,
    BatchError,
    NotFoundError,
    NeedsChoiceError,
    RenderError,
    SandboxError,
    SessionError,
    ValidationError,
    WorkerCrashed,
    WorkerStartError,
    WorkerTimeout,
)
from .catalog import describe_style_guide, list_style_guides, list_templates, template_recipe
from .worker import WorkerClient

__version__ = "0.6.0"

__all__ = [
    "AgentTools", "Astra", "AsyncAstra", "AsyncDocument", "AsyncTransaction", "Document", "Transaction", "WorkerClient",
    "describe_style_guide", "list_style_guides", "list_templates", "template_recipe",
    "AstraError", "BatchError", "NotFoundError", "NeedsChoiceError", "RenderError", "SandboxError", "SessionError", "ValidationError",
    "WorkerCrashed", "WorkerStartError", "WorkerTimeout", "__version__",
]
