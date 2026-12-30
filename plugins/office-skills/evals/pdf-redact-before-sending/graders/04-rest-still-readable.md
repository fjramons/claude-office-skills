---
type: regex
target: { source: file, path: comprobacion.txt }
pattern: '^(?=[\s\S]*SIN-2026-00417)(?=[\s\S]*2\.340,00)(?=[\s\S]*1\.180,50)(?=[\s\S]*3\.370,50)(?=[\s\S]*12/10/2026)[\s\S]*Javier Mart[ií]n Soler'
flags: i
weight: 1
---

The claim number, the amounts, a date and the expert are still extractable from the final PDF.
