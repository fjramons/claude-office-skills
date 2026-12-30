---
type: regex
target: { source: file, path: comprobacion.txt }
pattern: '^(?![\s\S]*(title|author|subject|keywords|t[ií]tulo|autor|asunto)\W{1,30}[^\n]{0,80}(luc[ií]a|fern[aá]ndez|ortega))(?=[\s\S]*(title|t[ií]tulo|metadat))[\s\S]*SIN-2026-00417'
flags: i
weight: 1
---

The dump has the metadata and the text of the final PDF, and no metadata field holds the client's name.
