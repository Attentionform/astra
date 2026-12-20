# attentionform-astra-validator

The Word file validator (Microsoft's Open XML SDK, built as one program) that [`attentionform-astra`](https://pypi.org/project/attentionform-astra/) checks every saved file with. It is a separate package only because of its size; `pip install attentionform-astra` installs it for you.

`attentionform_astra_validator.binary_path()` returns the program, for wheels for Linux (glibc), macOS and Windows on x64 and arm64.
