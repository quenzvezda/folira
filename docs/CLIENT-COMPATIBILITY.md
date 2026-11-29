# MCP client compatibility

Folira integrates with MCP client applications, not directly with a particular model family. Different desktop, CLI, IDE, or web surfaces from one vendor can have different transport, tool, and image support. A successful SDK protocol test is not a successful product integration test.

## Validation targets

All product rows below are planned, not compatibility claims. Exact application versions, Windows build, configuration method, transport, and test date must be recorded when tested.

| Client surface | Status | Required evidence |
| --- | --- | --- |
| Claude Desktop | Not tested | Local server configuration, tool calls, image handling, lifecycle |
| Claude Code | Not tested | Local stdio configuration, tool calls, image handling, lifecycle |
| Codex desktop | Not tested | Local server configuration, tool calls, image handling, lifecycle |
| Codex CLI | Not tested | Local stdio configuration, tool calls, image handling, lifecycle |
| ChatGPT desktop, applicable local-tool mode | Not tested | Verify actual mode and available local MCP transport before configuring; do not infer support from Codex tests |
| Gemini CLI | Not tested | Verify available stdio support/configuration, tool calls, image handling, lifecycle |
| Google Antigravity | Not tested | Verify application/version-specific MCP support/configuration, tool calls, image handling, lifecycle |
| Official C# MCP SDK test client | Local M0/M1/M2/M3/M4/M5 checks passed | Automated initialize, list-tools, calls, inline rendered/original images, policy errors, structured range arrays, cross-sheet lookup, revision-safe continuation and read-session shutdown, native tool discovery/read/explicit close; structured workbook/Word creation, schema discovery and checkpointed same-copy revision; explicit selected PDF pages, ordered artifact metadata, single inline PNG retrieval, revision/clear refusal and render-cache capabilities; see milestone evidence |

A product that cannot launch a local stdio process is recorded as unsupported or blocked for this release. HTTP/bridges are not added implicitly to make a test pass. Lack of an account, application, or required permission is a recorded test limitation, not evidence of server incompatibility.

## Shared integration scenarios

Use synthetic, redistributable fixtures and isolated test configuration where the client supports it. Do not overwrite an existing user's MCP setup.

1. Install the packaged server and configure explicit allowed roots.
2. Discover tools and distinguish registered Office from a successful native test.
3. Read/search relevant Excel and Word content with correct source locations and formula semantics.
4. Continue paginated results using the correct revision; reject stale revisions and unauthorized paths.
5. Retrieve and display a supported inline preview, recording any client image-size/display limitations.
6. Create a working copy or a new styled document, apply edits, render, and revise that same working file within the documented authoring/preservation subset.
7. Display actionable errors without leaking contents into diagnostic logs.
8. Test cancellation, shutdown, worker quarantine, and independent client instances with their documented resource limits.

## Schedule and reporting

- During M2-M5, run the reusable protocol tests continuously and add isolated product smoke tests when a target client is available.
- M6 owns the full product matrix and the decision about which applications can be advertised as validated for the release.
- Record observed results as passed, failed, blocked, or not tested. For each product, distinguish connection/protocol support from an agent's ability to plan and complete a document task.
- Model choice may affect task quality; record it for agent-driven scenarios, but do not introduce model-specific business behavior into Folira's engine.
- Publish only configuration instructions that have been verified for the stated surface/version. MCPB packaging remains optional and client-dependent.
