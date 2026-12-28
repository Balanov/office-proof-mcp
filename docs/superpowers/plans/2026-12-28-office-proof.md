# office-proof-mcp implementation plan (executed)

This plan was written on 28 December 2026 and executed the same day with test-driven development. The product is described in `README.md`; the measured comparison with the incumbents is in `bench/head_to_head.json`.

- [x] Task 1: OOXML helpers and the document modules (docx, xlsx, pptx)
- [x] Task 2: fail-closed `office_verify` with hash-chained evidence
- [x] Task 3: MCP tool registry and JSON-RPC server
- [x] Task 4: stdio, Streamable HTTP and CLI transports
- [x] Task 5: three-axis head-to-head benchmark against three incumbents
- [x] Task 6: bilingual README and CI

One finding changed the code while the plan ran: consistency evidence for label/value tables reported the label cell instead of the value cell. A test was added first, then `consistency.py` was fixed.

Result: 45 tests pass; on large documents the server returns 35.66x fewer tokens than office-word-mcp-server, 5.125x fewer than office-powerpoint-mcp-server and 6.37x fewer than excel-mcp-server for equivalent reads; `office_verify` detects 13 of 13 defective fixtures with 0 false alarms on 8 clean ones, and none of the incumbents offers whole-file verification.
