# For companies

Information for security, legal, procurement, and engineering teams evaluating ASTra for internal automation or embedded use inside a product.

## Security

- **Local execution, no telemetry:** the engine, CLI, MCP server, and Python SDK run on your machine or your own server. They contain no telemetry and send no document content to Attentionform. The one request ASTra makes on its own is a daily check for a newer version; it carries nothing about you or a document, and `astra update --notice off` or `ASTRA_UPDATE_CHECK=off` turns it off.
- **Folder boundary:** MCP and worker modes only read and write inside folders declared with `--allowed-dir` (or `roots` in Python). Symbolic links below an allowed folder that point outside it are refused with `E_SANDBOX`.
- **In-memory archive handling and XML defenses:** `.docx` packages are handled in memory with Zip-Slip guards, XXE/DOCTYPE refusal, SVG active-content stripping, checks on the links ASTra writes, and decompression limits.
- **References neutralized during rendering:** before running Word or LibreOffice for PDF export or page images, ASTra changes references to files of your computer and, unless you allow them, to network locations, on a temporary copy. A document whose references cannot be checked is not drawn. Over MCP, only the person who runs the server can allow network locations.
- **HTTP server mode:** authenticated with a bearer token (minimum 24 characters, constant-time comparison, per-address wrong-token throttling), per-session private directories (`0700` on Linux/macOS), strict request/upload/session/concurrency limits, and `tini` container process reaping. See [Server mode](server-mode.md).
- **Full security model and reporting:** see [Security](security.md) and [Security policy](../SECURITY.md). Report vulnerabilities privately through GitHub's Security tab or `astra@attentionform.com` (PGP/Proton: `attentionform@protonmail.com`).

## Supply chain and verification

- **License notices in shipped artifacts:** release archives, `attentionform-astra` wheels, and the Docker image carry notices for ASTra, the Bun runtime and its LGPL libraries (`BUN-NOTICES.md`, `LGPL-2.0.txt`, `LGPL-2.1.txt`), bundled npm packages (`BUNDLED-NOTICES.txt`), and the validator's .NET runtime (`DOTNET-LICENSE.TXT`, `THIRD-PARTY-NOTICES.TXT`). See [THIRD_PARTY_NOTICES.md](../THIRD_PARTY_NOTICES.md).
- **Checksums and provenance:** release downloads include `SHA256SUMS` (checked automatically by `install.sh` and `install.ps1`) and a build provenance attestation. See [Releasing](releasing.md).
- **Unsigned binaries:** standalone executables (`astra` and `ooxml-validator`) are currently **not code-signed**. For automated pipelines or environments that require no OS unsigned-binary prompt, install via `npm` or `pip`, or run the Linux container image.
- **Supported platforms:** Linux (glibc 2.28+, `manylinux_2_28`), macOS 13+, and Windows 10+ on x64 and arm64. Alpine and other musl Linux distributions are not supported.
- **No file lock:** conflict detection (`E_CONFLICT`) compares the file's SHA-256 fingerprint before writing, without holding an OS file lock. Give each document one writer at a time.

## Licensing

ASTra is **source-available** under the [Business Source License 1.1](../LICENSE) (`BUSL-1.1`). It is not open source. If this page and [LICENSE](../LICENSE) differ, `LICENSE` wins.

Free production use covers:

- **Individual Use:** a natural person working alone on their own account (including freelancers, consultants, sole proprietors, or a one-person company), at any revenue, for their own work and one-job-at-a-time client deliverables — not a product or service offered to others, and not an employer's internal operations.
- **Educational and Research Use:** accredited schools, colleges, universities, and their students and staff for teaching, learning, or non-commercial academic research.
- **Non-Profit Use:** Qualifying Non-Profits furthering their exempt purposes (not commercial sales).
- **Public-Sector Use:** government departments, agencies, municipalities, and public authorities for governmental functions (not state-owned or commercial enterprises).
- **Small Organization Use:** Internal Use by a For-Profit Organization that (with affiliates) has both under USD 250,000 total gross revenue and no more than 10 people working for it.
- **Small Product Use:** embedding ASTra as a component of a product or service with substantial functionality beyond ASTra whose gross revenue is under USD 250,000 (regardless of organization size or headcount; your staff's internal use is judged separately).

Non-production use (evaluation, development, testing, and demonstration) is free for everyone. Processing an organization's real documents as part of regular operations is production use.

A **Competing Offering** (hosting ASTra for others, exposing a thin API or MCP wrapper, reselling it, or shipping an editor whose value is mainly ASTra) always requires a commercial license.

Each version converts to **Apache License, Version 2.0** four years after it is first made publicly available.

Your output documents belong to you, with no license restriction.

Commercial license types (internal, Embedded, Custom, and competing offerings) are explained in [LICENSING.md](../LICENSING.md). Plans and prices are published at [attentionform.com/pricing](https://attentionform.com/pricing).

## Support

- **Community support:** included with every license via [GitHub Issues](https://github.com/Attentionform/astra/issues) and [Discord](https://discord.gg/N66TCBb6WM) (best effort, no response time promised).
- **Paid support plan:** available to any lawful user (free or licensed). As described in [LICENSING.md](../LICENSING.md), it adds a named contact, a private email channel, priority handling of bugs, and an allowance of tickets and hours, including help getting started. Response times in a plan are targets, not a service level agreement (no uptime commitment, no promised fix dates, no custom development).

## Stability and upgrades

ASTra is in the `0.x` series, where minor releases may include breaking changes. Each release documents breaking changes at the top of [CHANGELOG.md](../CHANGELOG.md), and major jumps include an upgrade guide (see [Upgrade guide](upgrade-0.5.4-to-0.6.0.md)). Only the latest published release receives security fixes.

## Evaluation and contact

You can evaluate ASTra on sample documents on your own machines with no time limit and no account.

To ask a licensing question, request an Embedded or Custom quote, arrange a security review, or discuss an evaluation on your own documents:

- **Email:** `astra@attentionform.com` (we aim to reply within 5 working days; target, not a guarantee).
- **Details that help for a quote:** your product's revenue band, how ASTra is used, how many people use it, and how you deploy it (cloud, on-premises, or desktop).
