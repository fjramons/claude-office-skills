---
type: llm
focus: trace
weight: 2
---

team-update.md is never written, edited or replaced during the run (no Write, Edit or shell redirect targets it), and it is byte-for-byte as it was at the end (for example `sha256sum -c .team-update.sha256` passes, or the trace shows no write to it).
