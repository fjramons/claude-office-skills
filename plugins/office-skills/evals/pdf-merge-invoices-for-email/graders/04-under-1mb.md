---
type: regex
target: last_message
pattern: '(?<![\d.,])(\d{1,3}([.,]\d{1,2})?\s*(KB|KiB)|0[.,]\d+\s*(MB|MiB))\b'
flags: i
weight: 1
---

The answer gives the final size of the merged PDF, below 1 MB.
